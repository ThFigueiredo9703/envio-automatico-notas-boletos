# -*- coding: utf-8 -*-
"""Envio automatico de notas fiscais e boletos por e-mail.

1. Pergunta qual pasta usar e olha cada subpasta (uma por administradora).
2. Considera so os PDFs soltos na subpasta, sem entrar nas pastas de dentro dela.
3. Envia um e-mail por administradora pelo Zoho Mail.
4. Depois de todos os envios, move o que foi aceito para "Enviados".
A senha e guardada uma vez, criptografada pelo Windows (DPAPI): so o mesmo usuario,
no mesmo computador, consegue abrir.
"""
import configparser
import csv
import ctypes
import datetime as dt
import os
import queue
import re
import smtplib
import ssl
import threading
import unicodedata
from email.message import EmailMessage
from email.utils import formatdate, make_msgid
from pathlib import Path

AQUI = Path(__file__).resolve().parent
ARQ_CONFIG = AQUI / "config.ini"
ARQ_EMAILS = AQUI / "emails.csv"
ARQ_CLIENTES = AQUI / "clientes_outros.csv"
ARQ_HISTORICO = AQUI / "historico_envios.csv"
ARQ_TEXTO = AQUI / "texto_do_email.txt"

ASSUNTO_PADRAO = "Notas Fiscais e Boletos"  # mude em config.ini, chave "assunto"
TEXTO_PADRAO = """{saudacao},
Segue em anexo, nota fiscal e boleto.
Favor acusar o recebimento deste e-mail.

Atenciosamente,
"""
TEXTO_ANTIGO = TEXTO_PADRAO.replace("{saudacao},", "{saudacao}")

# Destinatarios que ja vem prontos. Os demais se cadastram no botao "E-mails".
LISTA_VERSAO = "2026-12-17"  # ao mudar, a lista abaixo e aplicada uma vez sobre o cadastro
# Os destinatarios ficam em emails.csv (veja emails.exemplo.csv), fora do codigo.
EMAILS_PADRAO = {}
# Na pasta "Outros" quem manda e o nome do cliente no arquivo. Sem cadastro, nao mexe.
CLIENTES_VERSAO = "2026-12-17"  # ao mudar, a lista e aplicada uma vez sobre o cadastro
CLIENTES_PADRAO = {}  # clientes_outros.csv (veja clientes_outros.exemplo.csv)
# Nao sao administradoras. "Outros" tem regra propria (planejar_outros).
PASTAS_IGNORADAS = {"outros", "boletos cancelados", "nf e boletos pagos", "aguardando",
                    "enviado", "enviados", "pago", "pagos", "recebido", "recebidos"}
PASTA_DESTINO = "Enviados"

SIMULAR, TESTE, REAL = "Simulação", "Teste (só para mim)", "Envio real"
PADRAO_NOME = re.compile(r"^(nf\s*)?(\d[\d.]*)\s*-\s*(.+?)\.pdf$", re.I)
PADRAO_EMAIL = re.compile(r"^[^@\s,;<>]+@[^@\s,;<>]+\.[^@\s,;<>]+$")


# ------------------------------------------------------------------ utilidades
def normal(texto):
    """Compara nomes sem diferenciar acento, maiuscula ou espaco duplicado."""
    t = unicodedata.normalize("NFKD", texto)
    t = "".join(c for c in t if not unicodedata.combining(c))
    return " ".join(t.casefold().split())


def nome_pasta(pasta):
    return re.sub(r"^\d+\s+", "", pasta)


def separar_emails(texto):
    return [e.strip() for e in re.split(r"[,;\s]+", texto or "") if e.strip()]


def emails_validos(lista):
    return bool(lista) and all(PADRAO_EMAIL.match(e) for e in lista)


def saudacao(agora=None):
    return "Bom dia" if (agora or dt.datetime.now()).hour < 12 else "Boa tarde"


# --------------------------------------------------------------------- dados
def ler_config():
    c = configparser.ConfigParser(interpolation=None)
    c["geral"] = {
        "pasta": "",
        "remetente": "",
        "modo": SIMULAR,
        "assunto": ASSUNTO_PADRAO,
    }
    if ARQ_CONFIG.exists():
        c.read(ARQ_CONFIG, encoding="utf-8-sig")
    return c


def salvar_config(c):
    with open(ARQ_CONFIG, "w", encoding="utf-8") as f:
        c.write(f)


def chave_pasta(pasta):
    """'1 Alfa' e 'Alfa' sao a mesma administradora."""
    return normal(nome_pasta(pasta))


def ler_emails():
    """{chave da pasta: (pasta, emails)}"""
    r = {chave_pasta(p): (p, e) for p, e in EMAILS_PADRAO.items()}
    if ARQ_EMAILS.exists():
        with open(ARQ_EMAILS, encoding="utf-8-sig", newline="") as f:
            for l in csv.DictReader(f, delimiter=";"):
                if l.get("pasta") and not l.get("cliente"):
                    r[chave_pasta(l["pasta"])] = (nome_pasta(l["pasta"]), l.get("emails") or "")
    return r


def salvar_emails(dados):
    tmp = ARQ_EMAILS.with_suffix(".tmp")
    with open(tmp, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f, delimiter=";")
        w.writerow(["pasta", "emails"])
        w.writerows(sorted(dados.values()))
    os.replace(tmp, ARQ_EMAILS)


def ler_clientes():
    """Clientes da pasta Outros: {nome normalizado: (nome, emails)}"""
    if not ARQ_CLIENTES.exists():
        return {normal(c): (c, e) for c, e in CLIENTES_PADRAO.items()}
    with open(ARQ_CLIENTES, encoding="utf-8-sig", newline="") as f:
        return {normal(l["cliente"]): (l["cliente"], l.get("emails") or "")
                for l in csv.DictReader(f, delimiter=";") if l.get("cliente")}


def salvar_clientes(dados):
    tmp = ARQ_CLIENTES.with_suffix(".tmp")
    with open(tmp, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f, delimiter=";")
        w.writerow(["cliente", "emails"])
        w.writerows(sorted(dados.values()))
    os.replace(tmp, ARQ_CLIENTES)


def achar_clientes(arquivo, clientes):
    """Cadastros cujo nome aparece, em palavras inteiras, no nome do arquivo.
    Entre 'FERRAZ' e 'FERRAZ GASTRONOMIA' vale o mais completo."""
    def contem(texto, nome):
        return re.search(rf"(?<!\w){re.escape(nome)}(?!\w)", texto)
    nome = normal(arquivo.stem)
    achados = [c for c in clientes if contem(nome, c)]
    return [c for c in achados if not any(o != c and contem(o, c) for o in achados)]


def aplicar_lista(cfg):
    """Uma unica vez por versao: a lista do programa corrige o cadastro deste computador."""
    if cfg["geral"].get("lista_clientes", "") != CLIENTES_VERSAO:
        clientes = ler_clientes()
        clientes.update({normal(c): (c, e) for c, e in CLIENTES_PADRAO.items()})
        salvar_clientes(clientes)
        cfg["geral"]["lista_clientes"] = CLIENTES_VERSAO
        salvar_config(cfg)
    if cfg["geral"].get("lista", "") == LISTA_VERSAO:
        return
    dados = ler_emails()
    if ARQ_EMAILS.exists():
        ARQ_EMAILS.with_name("emails_anterior.csv").write_bytes(ARQ_EMAILS.read_bytes())
    dados.update({chave_pasta(p): (p, e) for p, e in EMAILS_PADRAO.items()})
    salvar_emails(dados)
    cfg["geral"]["lista"] = LISTA_VERSAO
    salvar_config(cfg)


# --------------------------------------------------------------- senha guardada
def arquivo_senha():
    """Fora da pasta do programa, para nao ir junto quando ela for copiada."""
    return Path(os.environ.get("LOCALAPPDATA") or Path.home()) / "EnvioDeNotas" / "senha.dat"


class _Blob(ctypes.Structure):
    _fields_ = [("tam", ctypes.c_uint32), ("dados", ctypes.POINTER(ctypes.c_ubyte))]


def _dpapi(funcao, dados, extra):
    def blob(b):
        buf = (ctypes.c_ubyte * len(b)).from_buffer_copy(b)
        return _Blob(len(b), ctypes.cast(buf, ctypes.POINTER(ctypes.c_ubyte))), buf
    (ent, _g1), (ext, _g2), sai = blob(dados), blob(extra), _Blob()
    f = getattr(ctypes.windll.crypt32, funcao)
    pb = ctypes.POINTER(_Blob)
    f.argtypes = [pb, ctypes.c_void_p, pb, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_uint32, pb]
    f.restype = ctypes.c_int
    if not f(ctypes.byref(ent), None, ctypes.byref(ext), None, None, 1, ctypes.byref(sai)):
        raise OSError("o Windows não abriu a senha guardada")
    try:
        return ctypes.string_at(sai.dados, sai.tam)
    finally:
        livre = ctypes.windll.kernel32.LocalFree
        livre.argtypes, livre.restype = [ctypes.c_void_p], ctypes.c_void_p
        livre(ctypes.cast(sai.dados, ctypes.c_void_p))


def guardar_senha(remetente, senha):
    try:
        cifra = _dpapi("CryptProtectData", senha.encode("utf-8"), remetente.lower().encode("utf-8"))
        arq = arquivo_senha()
        arq.parent.mkdir(parents=True, exist_ok=True)
        arq.write_bytes(cifra)
        return True
    except (OSError, AttributeError):
        return False


def senha_guardada(remetente):
    """Vazio se nao houver senha, ou se for de outro e-mail, usuario ou computador."""
    try:
        return _dpapi("CryptUnprotectData", arquivo_senha().read_bytes(),
                      remetente.lower().encode("utf-8")).decode("utf-8")
    except (OSError, AttributeError, ValueError):
        return ""


def esquecer_senha():
    arquivo_senha().unlink(missing_ok=True)


def ler_historico():
    """{(pasta, arquivo): ultima linha}"""
    if not ARQ_HISTORICO.exists():
        return {}
    with open(ARQ_HISTORICO, encoding="utf-8-sig", newline="") as f:
        return {(l["pasta"], l["arquivo"]): l for l in csv.DictReader(f, delimiter=";")}


def gravar_historico(env, resultado):
    """O historico pode estar aberto no Excel: isso nao pode impedir a mudanca de pasta."""
    try:
        _gravar_historico(env, resultado)
    except OSError:
        pass


def _gravar_historico(env, resultado):
    novo = not ARQ_HISTORICO.exists()
    with open(ARQ_HISTORICO, "a", encoding="utf-8-sig" if novo else "utf-8", newline="") as f:
        w = csv.writer(f, delimiter=";")
        if novo:
            w.writerow(["quando", "resultado", "pasta", "arquivo", "destinatarios"])
        for a in env.a_enviar:
            w.writerow([dt.datetime.now().strftime("%d/%m/%Y %H:%M"), resultado, chave_pasta(env.pasta),
                        a.name, ", ".join(env.para)])


# ---------------------------------------------------------------- planejamento
class Envio:
    """Um e-mail: uma administradora com todos os PDFs soltos na pasta dela."""
    def __init__(self, caminho, arquivos, cliente=""):
        self.cliente = cliente  # so na pasta Outros
        self.pasta, self.caminho, self.arquivos = caminho.name, caminho, arquivos
        self.a_enviar, self.para = list(arquivos), []
        self.problemas = {}  # arquivo -> texto
        self.bloqueio = self.aviso = ""

    @property
    def titulo(self):
        return nome_pasta(self.pasta) + (f": {self.cliente}" if self.cliente else "")

    @property
    def destino(self):
        for d in self.caminho.iterdir():
            if d.is_dir() and normal(d.name) == normal(PASTA_DESTINO):
                return d
        return self.caminho / PASTA_DESTINO

    @property
    def so_mover(self):
        return not self.a_enviar


def subpastas(raiz):
    return [d for d in sorted(Path(raiz).iterdir(), key=lambda d: chave_pasta(d.name))
            if d.is_dir() and not d.name.startswith(".") and chave_pasta(d.name) not in PASTAS_IGNORADAS]


def pdfs_soltos(pasta):
    return sorted((a for a in pasta.iterdir() if a.is_file() and a.suffix.lower() == ".pdf"),
                  key=lambda a: (re.sub(r"^nf\s*", "", a.name.lower()), a.name.lower()))


def planejar_outros(raiz):
    """Um Envio por cliente cadastrado. Devolve tambem os PDFs em que nao se mexe."""
    clientes, hist = ler_clientes(), ler_historico()
    envios, parados = [], []
    for pasta in Path(raiz).iterdir():
        if not pasta.is_dir() or chave_pasta(pasta.name) != "outros":
            continue
        grupos = {}
        for a in pdfs_soltos(pasta):
            achados = achar_clientes(a, clientes)
            if len(achados) == 1:  # nenhum ou mais de um: nao adivinhar
                grupos.setdefault(achados[0], []).append(a)
            else:
                parados.append(a)
        for c in sorted(grupos):
            e = Envio(pasta, grupos[c], clientes[c][0])
            e.para = separar_emails(clientes[c][1])
            avaliar(e, hist)
            envios.append(e)
    return envios, parados


def planejar(raiz):
    """Um Envio para cada subpasta com PDF solto. Nao altera nada."""
    emails, hist = ler_emails(), ler_historico()
    envios = []
    for pasta in subpastas(raiz):
        pdfs = pdfs_soltos(pasta)
        if pdfs:
            e = Envio(pasta, pdfs)
            e.para = separar_emails(emails.get(chave_pasta(pasta.name), ("", ""))[1])
            avaliar(e, hist)
            envios.append(e)
    return envios


def conferir_pares(arquivos):
    """Aponta nota sem boleto, boleto sem nota e nomes que nao batem."""
    grupos, prob = {}, {}
    for a in arquivos:
        m = PADRAO_NOME.match(a.name)
        if m:
            grupos.setdefault(m[2].replace(".", ""), []).append((a, bool(m[1]), normal(m[3])))
        else:
            prob[a] = "Nome fora do padrão"
    for g in grupos.values():
        notas = sum(n for _, n, _ in g)
        boletos = len(g) - notas
        t = ("Falta o boleto" if not boletos else "Falta a nota" if not notas else
             "Número repetido" if len(g) > 2 else
             "Cliente diferente na nota e no boleto" if len({c for *_, c in g}) > 1 else "")
        if t:
            prob.update({a: t for a, *_ in g})
    return prob


def avaliar(e, hist):
    def situacao(a):
        return hist.get((chave_pasta(e.pasta), a.name), {}).get("resultado")
    e.a_enviar = [a for a in e.arquivos if situacao(a) != "ENVIADO"]
    e.problemas = conferir_pares(e.a_enviar)
    destino = e.destino
    if any((destino / a.name).exists() for a in e.arquivos):
        e.bloqueio = f"Já existe arquivo com esse nome em {destino.name}"
    elif e.so_mover:
        e.aviso = "Já enviado antes; falta só mover"
    elif not e.para:
        e.bloqueio = "Sem e-mail cadastrado (clique duas vezes)"
    elif not emails_validos(e.para):
        e.bloqueio = "E-mail inválido (clique duas vezes)"
    elif any(situacao(a) == "INCERTO" for a in e.a_enviar):
        e.aviso = "Envio anterior incerto: confira os Enviados do Zoho"
    elif e.problemas:
        e.aviso = "Confira: " + "; ".join(sorted(set(e.problemas.values()))) + ". Marque para enviar assim"


# ----------------------------------------------------------------------- envio
class NaoEnviado(Exception):
    """Com certeza nao saiu."""


class Incerto(Exception):
    """A conexao caiu no meio: pode ter saido."""


def ler_texto():
    if not ARQ_TEXTO.exists():
        ARQ_TEXTO.write_text(TEXTO_PADRAO, encoding="utf-8")
    texto = ARQ_TEXTO.read_text(encoding="utf-8-sig")
    if texto.strip() == TEXTO_ANTIGO.strip():
        ARQ_TEXTO.write_text(TEXTO_PADRAO, encoding="utf-8")
        texto = TEXTO_PADRAO
    return texto


def montar(env, remetente, modo, agora=None):
    assunto = ler_config()["geral"].get("assunto") or ASSUNTO_PADRAO
    m = EmailMessage()
    m["From"] = remetente
    if modo == TESTE:
        m["To"] = remetente
        m["Subject"] = f"[TESTE, iria para {', '.join(env.para)}] {assunto}"
    else:
        m["To"] = env.para[0]
        if env.para[1:]:
            m["Cc"] = ", ".join(env.para[1:])
        m["Subject"] = assunto
    m["Date"] = formatdate(localtime=True)
    m["Message-ID"] = make_msgid(domain=remetente.split("@")[-1])
    m.set_content(ler_texto().replace("{saudacao}", saudacao(agora)))
    for a in env.a_enviar:
        m.add_attachment(a.read_bytes(), maintype="application", subtype="pdf", filename=a.name)
    return m


def servidores(remetente):
    """Conta @zoho usa smtp; dominio proprio usa smtppro. Tenta o outro se recusar."""
    s = ["smtppro.zoho.com", "smtp.zoho.com"]
    return s[::-1] if "@zoho" in remetente.lower() else s


def conectar(remetente, senha):
    erro = None
    for host in servidores(remetente):
        try:
            s = smtplib.SMTP_SSL(host, 465, timeout=40, context=ssl.create_default_context())
        except (OSError, smtplib.SMTPException) as ex:
            raise NaoEnviado(f"Sem conexão com o Zoho: {ex}") from ex
        try:
            s.login(remetente, senha)
            return s
        except smtplib.SMTPAuthenticationError as ex:
            s.close()
            erro = ex
        except (OSError, smtplib.SMTPException) as ex:
            s.close()
            raise NaoEnviado(f"Falha ao entrar no Zoho: {ex}") from ex
    raise NaoEnviado("O Zoho recusou o e-mail ou a senha. Se usa verificação em duas "
                     "etapas, gere uma senha de aplicativo.") from erro


def enviar(env, remetente, senha, modo):
    """Devolve enderecos recusados (normalmente vazio)."""
    msg = montar(env, remetente, modo)
    s = conectar(remetente, senha)
    try:
        return list(s.send_message(msg))
    except (smtplib.SMTPServerDisconnected, OSError) as ex:
        if isinstance(ex, smtplib.SMTPResponseException) or isinstance(
                ex, (smtplib.SMTPRecipientsRefused, smtplib.SMTPNotSupportedError)):
            raise NaoEnviado(f"O Zoho recusou: {ex}") from ex
        raise Incerto(str(ex)) from ex
    finally:
        s.close()


def conferir_livres(env):
    """No Windows, renomear um arquivo aberto falha: melhor descobrir antes de enviar."""
    for a in env.arquivos:
        if not a.exists():
            raise NaoEnviado(f"Arquivo não encontrado: {a.name}")
        try:
            os.rename(a, a)
        except OSError as ex:
            raise NaoEnviado(f"Feche o arquivo {a.name} e tente de novo") from ex


def mover(env):
    feitos = []
    env.destino.mkdir(exist_ok=True)
    for a in env.arquivos:
        alvo = env.destino / a.name
        if alvo.exists():
            raise OSError(f"{a.name} já existe em {env.destino.name}")
        try:
            os.rename(a, alvo)  # preserva a data de modificacao
        except OSError:
            for x in feitos:  # tudo ou nada: nunca separar a nota do boleto
                os.rename(env.destino / x.name, x)
            raise
        feitos.append(a)


def etapa_envio(env, remetente, senha, modo):
    """Etapa 1. Devolve (pode seguir para mover, deu certo, texto)."""
    if env.bloqueio:
        return False, False, env.bloqueio
    if modo == SIMULAR:
        return False, True, (f"Simulado: {'só moveria' if env.so_mover else 'enviaria e moveria'} "
                             f"para {env.destino.name}")
    try:
        if modo == TESTE:
            if env.so_mover:
                return False, True, "Nada a enviar"
            enviar(env, remetente, senha, modo)
            return False, True, "Teste enviado para você; nada foi movido"
        conferir_livres(env)
        if env.so_mover:
            return True, True, "Já enviado antes"
        recusados = enviar(env, remetente, senha, modo)
    except NaoEnviado as ex:
        return False, False, f"NÃO enviado. {ex}"
    except Incerto as ex:
        if modo == REAL:
            gravar_historico(env, "INCERTO")
        return False, False, f"A conexão caiu. Confira os Enviados do Zoho antes de repetir ({ex})"
    except Exception as ex:  # noqa: BLE001 - mostrar ao usuario em vez de fechar
        return False, False, f"Erro, confira os Enviados do Zoho: {ex}"
    gravar_historico(env, "ENVIADO")
    if recusados:
        return True, False, f"Enviado, mas recusado para {', '.join(recusados)}"
    return True, True, "Enviado"


def etapa_mover(env, ok, texto):
    """Etapa 2, so para o que o Zoho aceitou."""
    try:
        mover(env)
    except OSError as ex:
        return False, f"{texto}, mas NÃO movido: {ex}"
    return ok, f"{texto}; movido para {env.destino.name}"


def executar(envios, remetente, senha, modo, avisar):
    """Envia tudo primeiro; so depois move. avisar(indice, ok ou None, texto)."""
    mover_depois = []
    for n, e in enumerate(envios):
        avisar(n, None, "Enviando..." if modo != SIMULAR else "Simulando...")
        segue, ok, txt = etapa_envio(e, remetente, senha, modo)
        if segue:
            mover_depois.append((n, e, ok, txt))
            avisar(n, None, txt + "; aguardando os demais")
        else:
            avisar(n, ok, txt)
    for n, e, ok, txt in mover_depois:
        avisar(n, *etapa_mover(e, ok, txt))


# ---------------------------------------------------------------------- janela
COR = {
    "fundo": "#F3F5F7", "branco": "#FFFFFF", "linha": "#DDE2E8", "tinta": "#18222F", "cinza": "#5B6776",
    "apagado": "#A3ADB8", "leve": "#E9EDF1", "marca": "#0E5A67", "marca_clara": "#E2F0F2", "marca_viva": "#0A4650",
    "certo": "#17693A", "certo_f": "#E1F3E7", "aviso": "#8A4B00", "aviso_f": "#FDF0DA",
    "erro": "#A8231B", "erro_f": "#FCE8E6",
}
TONS = {"pronto": ("marca", "marca_clara"), "certo": ("certo", "certo_f"), "aviso": ("aviso", "aviso_f"),
        "erro": ("erro", "erro_f"), "andando": ("cinza", "leve")}
EXPLICA = {
    SIMULAR: "Só mostra o que seria feito. Nada é enviado nem movido.",
    TESTE: "Os e-mails chegam só para você. Nenhum arquivo é movido.",
    REAL: "Envia para os clientes e move os arquivos para Enviados.",
}


def abrir_janela():
    import tkinter as tk
    import tkinter.font as tkfont
    from tkinter import filedialog, ttk

    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(1)  # texto nitido no Windows
    except (AttributeError, OSError):
        pass

    def redondo(cv, x1, y1, x2, y2, r, **k):
        p = (x1 + r, y1, x2 - r, y1, x2, y1, x2, y1 + r, x2, y2 - r, x2, y2, x2 - r, y2, x1 + r, y2,
             x1, y2, x1, y2 - r, x1, y1 + r, x1, y1)
        pontos = []
        for i in range(0, len(p), 2):  # pontos dobrados deixam os lados retos
            canto = i // 2 in (2, 5, 8, 11)
            pontos += p[i:i + 2] if canto else p[i:i + 2] * 2
        return cv.create_polygon(pontos, smooth=True, **k)

    class Botao(tk.Canvas):
        CORES = {"primario": ("marca", "marca_viva", "branco", "marca"),
                 "comum": ("branco", "leve", "tinta", "linha"),
                 "leve": ("branco", "leve", "marca", "branco")}

        def __init__(self, pai, texto, comando, tipo="comum", alto=36):
            self.app = pai.winfo_toplevel().app
            super().__init__(pai, bg=pai["bg"], highlightthickness=0, bd=0, height=self.app.px(alto), takefocus=1,
                             cursor="hand2")
            self.texto, self.comando, self.tipo, self.ativo, self.sobre = texto, comando, tipo, True, False
            self.bind("<ButtonRelease-1>", lambda ev: self.invoke() if 0 <= ev.x < self.winfo_width()
                      and 0 <= ev.y < self.winfo_height() else None)
            for t in ("<Return>", "<space>"):
                self.bind(t, lambda _: self.invoke() or "break")
            self.bind("<Enter>", lambda _: self.passar(True))
            self.bind("<Leave>", lambda _: self.passar(False))
            for t in ("<FocusIn>", "<FocusOut>", "<Configure>"):
                self.bind(t, lambda _: self.desenhar())
            self.mudar(texto)

        def mudar(self, texto=None, ativo=None):
            self.texto = self.texto if texto is None else texto
            self.ativo = self.ativo if ativo is None else ativo
            folga = 40 if self.tipo == "primario" else 28
            self.config(width=self.app.f_forte.measure(self.texto) + self.app.px(folga),
                        cursor="hand2" if self.ativo else "arrow", takefocus=1 if self.ativo else 0)
            self.desenhar()

        def passar(self, sobre):
            self.sobre = sobre
            self.desenhar()

        def desenhar(self):
            self.delete("all")
            fundo, viva, letra, borda = (COR[c] for c in self.CORES[self.tipo])
            if not self.ativo:
                fundo, letra, borda = COR["leve"], COR["apagado"], COR["leve"]
            elif self.sobre:
                fundo = viva
            la, al = self.winfo_width(), self.winfo_height()
            if la < 3:
                la, al = int(self["width"]), int(self["height"])
            foco = self.focus_get() is self if self.winfo_ismapped() else False
            redondo(self, 1, 1, la - 2, al - 2, self.app.px(7), fill=fundo,
                    outline=COR["tinta"] if foco else borda, width=2 if foco else 1)
            self.create_text(la / 2, al / 2, text=self.texto, fill=letra, font=self.app.f_forte)

        def invoke(self):
            if self.ativo:
                self.comando()

    class Modos(tk.Canvas):
        """Simulacao | Teste | Envio real"""
        OPCOES = (SIMULAR, TESTE, REAL)

        def __init__(self, pai, var, comando):
            self.app, self.var, self.comando, self.ativo = pai.winfo_toplevel().app, var, comando, True
            self.lag = [self.app.f_forte.measure(o) + self.app.px(32) for o in self.OPCOES]
            super().__init__(pai, bg=pai["bg"], highlightthickness=0, width=sum(self.lag) + self.app.px(8),
                             height=self.app.px(40), takefocus=1, cursor="hand2")
            self.bind("<Button-1>", self.clique)
            self.bind("<Left>", lambda _: self.andar(-1))
            self.bind("<Right>", lambda _: self.andar(1))
            for t in ("<FocusIn>", "<FocusOut>"):
                self.bind(t, lambda _: self.desenhar())
            self.desenhar()

        def clique(self, ev):
            x = self.app.px(4)
            for o, la in zip(self.OPCOES, self.lag):
                if x <= ev.x < x + la:
                    self.escolher(o)
                x += la

        def andar(self, d):
            i = self.OPCOES.index(self.var.get()) + d
            if 0 <= i < len(self.OPCOES):
                self.escolher(self.OPCOES[i])

        def escolher(self, o):
            if self.ativo and o != self.var.get():
                self.var.set(o)
                self.comando()

        def desenhar(self):
            self.delete("all")
            px, al = self.app.px, int(self["height"])
            foco = self.focus_get() is self if self.winfo_ismapped() else False
            redondo(self, 1, 1, int(self["width"]) - 2, al - 2, px(9), fill=COR["leve"],
                    outline=COR["tinta"] if foco else COR["leve"])
            x = px(4)
            for o, la in zip(self.OPCOES, self.lag):
                sel = o == self.var.get()
                if sel:
                    cor = {SIMULAR: "branco", TESTE: "aviso_f", REAL: "marca"}[o]
                    redondo(self, x, px(4), x + la, al - px(5), px(7), fill=COR[cor], outline=COR[cor])
                letra = ("branco" if o == REAL else "aviso" if o == TESTE else "tinta") if sel else "cinza"
                self.create_text(x + la / 2, al / 2, text=o, font=self.app.f_forte,
                                 fill=COR[letra] if self.ativo or sel else COR["apagado"])
                x += la

    class Rolagem(tk.Canvas):
        """Barra de rolagem fina."""
        def __init__(self, pai, mover_para):
            self.app, self.mover, self.a, self.b, self.pega = pai.winfo_toplevel().app, mover_para, 0.0, 1.0, 0
            super().__init__(pai, bg=pai["bg"], width=self.app.px(12), highlightthickness=0)
            self.bind("<Button-1>", self.pegar)
            self.bind("<B1-Motion>", lambda ev: self.mover("moveto", ev.y / max(1, self.winfo_height()) - self.pega))
            self.bind("<Configure>", lambda _: self.set(self.a, self.b))

        def pegar(self, ev):
            f = ev.y / max(1, self.winfo_height())
            self.pega = f - self.a if self.a <= f <= self.b else (self.b - self.a) / 2
            self.mover("moveto", f - self.pega)

        def set(self, a, b):
            self.a, self.b = float(a), float(b)
            self.delete("all")
            if self.b - self.a < 0.999:
                al, px = self.winfo_height(), self.app.px
                y1 = self.a * al
                redondo(self, px(3), y1 + 1, px(9), max(y1 + px(24), self.b * al - 1), px(3), fill="#BAC3CD", outline="")

    class Lista(tk.Frame):
        """Um cartao por e-mail, desenhado em um unico canvas."""
        def __init__(self, pai):
            super().__init__(pai, bg=COR["fundo"])
            self.app = pai.winfo_toplevel().app
            self.cv = tk.Canvas(self, bg=COR["fundo"], highlightthickness=0, takefocus=1,
                                yscrollincrement=self.app.px(24))
            barra = Rolagem(self, self.cv.yview)
            barra.pack(side="right", fill="y", padx=(0, self.app.px(6)))
            self.cv.configure(yscrollcommand=barra.set)
            self.cv.pack(fill="both", expand=True, padx=(self.app.px(24), self.app.px(6)))
            self.itens, self.ordem, self.foco, self.areas = {}, [], None, {}
            self.cv.bind("<Configure>", lambda _: self.desenhar())
            self.cv.bind("<Button-1>", self.clique)
            self.cv.bind("<Motion>", self.mexer)
            self.cv.bind("<FocusIn>", lambda _: self.desenhar())
            self.cv.bind("<FocusOut>", lambda _: self.desenhar())
            for t, f in (("<Up>", lambda: self.andar(-1)), ("<Down>", lambda: self.andar(1)),
                         ("<space>", lambda: self.foco and self.app.alternar(self.foco)),
                         ("<Return>", lambda: self.foco and self.dobrar(self.foco))):
                self.cv.bind(t, lambda _, f=f: (f(), "break")[1])

        def rodar(self, n):
            if self.cv.yview() != (0.0, 1.0):
                self.cv.yview_scroll(n, "units")

        def carregar(self, itens):
            self.itens, self.ordem, self.foco = itens, list(itens), None
            self.cv.yview_moveto(0)
            self.desenhar()

        def andar(self, d):
            if self.ordem:
                i = self.ordem.index(self.foco) + d if self.foco in self.ordem else 0
                self.foco = self.ordem[max(0, min(len(self.ordem) - 1, i))]
                self.desenhar()
                self.mostrar(self.foco)

        def mostrar(self, i):
            y1, y2 = self.itens[i]["y"]
            total, alt = max(1, self.total), self.cv.winfo_height()
            topo = self.cv.canvasy(0)
            if y1 < topo or y2 - y1 > alt:
                self.cv.yview_moveto(y1 / total)
            elif y2 > topo + alt:
                self.cv.yview_moveto((y2 - alt + self.app.px(12)) / total)

        def dobrar(self, i):
            self.itens[i]["aberto"] = not self.itens[i]["aberto"]
            self.desenhar()

        def achar(self, ev):
            x, y = self.cv.canvasx(ev.x), self.cv.canvasy(ev.y)
            for (x1, y1, x2, y2), acao in self.areas.items():
                if x1 <= x <= x2 and y1 <= y <= y2:
                    return acao
            return None

        def mexer(self, ev):
            self.cv.config(cursor="hand2" if self.achar(ev) else "")

        def clique(self, ev):
            self.cv.focus_set()
            acao = self.achar(ev)
            if acao:
                que, i = acao
                self.foco = i
                {"marcar": self.app.alternar, "email": self.app.editar_email, "dobrar": self.dobrar}[que](i)

        def caber(self, texto, fonte, larg):
            if fonte.measure(texto) <= larg:
                return texto
            while texto and fonte.measure(texto + "…") > larg:
                texto = texto[:-1]
            return texto + "…"

        def desenhar(self):
            cv, px, app = self.cv, self.app.px, self.app
            cv.delete("all")
            self.areas = {}
            larg, y = cv.winfo_width() - 2, px(4)
            if larg < px(200):
                return
            if not self.itens:
                t, s = app.vazio
                meio = cv.winfo_height() / 2
                cv.create_text(larg / 2, meio - px(14), text=t, font=app.f_titulo, fill=COR["tinta"])
                cv.create_text(larg / 2, meio + px(14), text=s, font=app.f_texto, fill=COR["cinza"],
                               width=larg - px(40), justify="center", anchor="n")
            for i in self.ordem:
                y = self.cartao(i, y, larg) + px(10)
            self.total = max(y, cv.winfo_height())
            cv.configure(scrollregion=(0, 0, larg, self.total))

        def cartao(self, i, y, larg):
            cv, px, app, it = self.cv, self.app.px, self.app, self.itens[i]
            e = it["e"]
            base, y0 = cv.create_line(0, 0, 0, 0), y
            # caixa de marcar
            cx, cy, marcado = px(18), y + px(24), i in app.marcados
            if e.bloqueio:
                cv.create_line(cx + px(4), cy + px(9), cx + px(14), cy + px(9), fill=COR["apagado"], width=px(2))
            else:
                redondo(cv, cx, cy, cx + px(18), cy + px(18), px(4), fill=COR["marca" if marcado else "branco"],
                        outline=COR["marca" if marcado else "apagado"])
                if marcado:
                    cv.create_line(cx + px(4), cy + px(9), cx + px(8), cy + px(13), cx + px(14), cy + px(5),
                                   fill="white", width=px(2))
            # direita: seta, etiqueta e contagem
            sx, sy = larg - px(24), y + px(32)
            d = px(3) if it["aberto"] else -px(3)
            cv.create_line(sx - px(5), sy - d, sx, sy + d, sx + px(5), sy - d, fill=COR["cinza"], width=px(2))
            letra, fundo = (COR[c] for c in TONS[it["tom"]])
            wt = app.f_peq_forte.measure(it["etiqueta"])
            ex = larg - px(48)
            redondo(cv, ex - wt - px(20), sy - px(12), ex, sy + px(12), px(11), fill=fundo, outline=fundo)
            cv.create_text(ex - wt / 2 - px(10), sy, text=it["etiqueta"], font=app.f_peq_forte, fill=letra)
            n = len(e.arquivos)
            cont = f"{n} PDF" + ("s" if n > 1 else "")
            cv.create_text(ex - wt - px(34), sy, text=cont, font=app.f_peq, fill=COR["cinza"], anchor="e")
            fim = ex - wt - px(50) - app.f_peq.measure(cont)
            # nome e destinatario
            tx = px(50)
            cv.create_text(tx, y + px(22), text=self.caber(it["nome"], app.f_nome, fim - tx), font=app.f_nome,
                           fill=COR["tinta"], anchor="w")
            para = ", ".join(e.para) if e.para else "Cadastrar e-mail"
            para = self.caber(para, app.f_texto, fim - tx)
            cv.create_text(tx, y + px(44), text=para, font=app.f_texto, anchor="w",
                           fill=COR["cinza" if e.para else "marca"])
            self.areas[(tx, y + px(34), tx + app.f_texto.measure(para), y + px(54))] = ("email", i)
            if not e.bloqueio:
                self.areas[(0, y, tx - px(4), y + px(64))] = ("marcar", i)
            self.areas[(0, y, larg, y + px(64))] = ("dobrar", i)
            y += px(64)
            if it["texto"]:
                t = cv.create_text(tx, y - px(4), text=it["texto"], font=app.f_texto, fill=letra, anchor="nw",
                                   width=larg - tx - px(24))
                y = cv.bbox(t)[3] + px(12)
            if it["aberto"]:
                cv.create_line(px(1), y, larg - px(1), y, fill=COR["linha"])
                y += px(8)
                for linha in self.pares(e.arquivos):
                    col = (larg - tx - px(16)) / 2
                    for k, a in enumerate(linha):
                        x = tx + k * col
                        pr = e.problemas.get(a, "")
                        dia = f"{it['datas'][a]:%d/%m/%Y}" + (f" · {pr}" if pr else "")
                        ld = app.f_peq.measure(dia)
                        cv.create_text(x, y + px(13), anchor="w", font=app.f_texto, fill=COR["tinta"],
                                       text=self.caber(a.name, app.f_texto, col - ld - px(36)))
                        cv.create_text(x + col - px(20), y + px(13), anchor="e", text=dia, font=app.f_peq,
                                       fill=COR["aviso" if pr or it["datas"][a] < dt.date.today() else "cinza"])
                    y += px(26)
                y += px(8)
            foco = self.foco == i and cv.focus_get() is cv
            r = redondo(cv, 1, y0, larg - 1, y, px(10), fill="white", outline=COR["marca" if foco else "linha"],
                        width=2 if foco else 1)
            cv.tag_lower(r, base)
            cv.delete(base)
            it["y"] = (y0, y)
            return y

        @staticmethod
        def pares(arquivos):
            """Boleto e nota do mesmo numero lado a lado."""
            g = {}
            for a in arquivos:
                m = PADRAO_NOME.match(a.name)
                g.setdefault(m[2].replace(".", "") if m else a.name, []).append(a)
            return [v[k:k + 2] for v in g.values() for k in range(0, len(v), 2)]

    class Janela(tk.Tk):
        def __init__(self):
            super().__init__()
            self.app = self
            self.escala = max(1.0, self.winfo_fpixels("1i") / 96)
            self.title("Envio de notas e boletos")
            la = min(self.px(1040), self.winfo_screenwidth() - 40)
            al = min(self.px(680), self.winfo_screenheight() - 100)
            self.geometry(f"{la}x{al}")
            self.minsize(min(self.px(820), la), min(self.px(480), al))
            self.configure(bg=COR["fundo"])
            fam = "Segoe UI" if "Segoe UI" in tkfont.families(self) else "TkDefaultFont"
            fam = tkfont.nametofont("TkDefaultFont").actual("family") if fam == "TkDefaultFont" else fam

            def fonte(tam, peso="normal"):
                return tkfont.Font(self, family=fam, size=-self.px(tam), weight=peso)
            self.f_titulo, self.f_nome = fonte(20, "bold"), fonte(15, "bold")
            self.f_texto, self.f_forte = fonte(13), fonte(13, "bold")
            self.f_peq, self.f_peq_forte = fonte(12), fonte(12, "bold")
            est = ttk.Style(self)
            est.theme_use("clam")
            est.configure("Treeview", rowheight=self.px(34), font=self.f_texto, background="white", borderwidth=0,
                          fieldbackground="white", foreground=COR["tinta"], relief="flat")
            est.layout("Treeview", [("Treeview.treearea", {"sticky": "nswe"})])
            est.map("Treeview", background=[("selected", COR["marca_clara"])], foreground=[("selected", COR["tinta"])])
            est.configure("Treeview.Heading", font=self.f_peq_forte, background="white", foreground=COR["cinza"],
                          relief="flat", borderwidth=0, padding=(0, self.px(6)))
            est.map("Treeview.Heading", background=[("active", "white")])

            self.cfg = ler_config()
            aplicar_lista(self.cfg)
            self.senha, self.linhas, self.marcados, self.senha_nova = "", {}, set(), False
            self.fila, self.ocupado, self.raiz, self.aviso_rodape = queue.Queue(), False, None, ""
            self.vazio = ("Escolha a pasta das notas", "Clique em Escolher pasta para começar.")
            px, B = self.px, COR["branco"]

            topo = tk.Frame(self, bg=B, padx=px(24), pady=px(16))
            topo.pack(fill="x")
            botoes = tk.Frame(topo, bg=B)
            botoes.pack(side="right")
            self.b_pasta = Botao(botoes, "Escolher pasta", self.escolher)
            self.b_atualizar = Botao(botoes, "Atualizar", self.atualizar)
            self.b_emails = Botao(botoes, "E-mails", self.cadastro)
            self.b_cfg = Botao(botoes, "Minha conta", self.configurar)
            for b in (self.b_pasta, self.b_atualizar, self.b_emails, self.b_cfg):
                b.pack(side="left", padx=(px(8), 0))
            tk.Label(topo, text="Notas e boletos", bg=B, fg=COR["tinta"], font=self.f_titulo).pack(anchor="w")
            self.l_pasta = tk.Label(topo, bg=B, fg=COR["cinza"], font=self.f_texto, anchor="w")
            self.l_pasta.pack(fill="x")
            tk.Frame(self, bg=COR["linha"], height=1).pack(fill="x")

            faixa = tk.Frame(self, bg=COR["fundo"], padx=px(24), pady=px(14))
            faixa.pack(fill="x")
            modo = self.cfg["geral"]["modo"]
            self.modo = tk.StringVar(self, value=modo if modo in EXPLICA else SIMULAR)
            self.c_modo = Modos(faixa, self.modo, self.mudou_modo)
            self.c_modo.pack(side="left")
            self.l_modo = tk.Label(faixa, bg=COR["fundo"], fg=COR["cinza"], font=self.f_texto, anchor="w")
            self.l_modo.pack(side="left", padx=px(16))

            rodape = tk.Frame(self, bg=B, padx=px(24), pady=px(14))
            rodape.pack(side="bottom", fill="x")
            tk.Frame(self, bg=COR["linha"], height=1).pack(side="bottom", fill="x")
            self.b_enviar = Botao(rodape, "Simular", self.iniciar, "primario", 42)
            self.b_enviar.pack(side="right", padx=(px(16), 0))
            self.l_resumo = tk.Label(rodape, bg=B, fg=COR["tinta"], font=self.f_forte, anchor="w")
            self.l_resumo.pack(fill="x")
            self.info = tk.Label(rodape, bg=B, fg=COR["cinza"], font=self.f_texto, anchor="w", justify="left")
            self.info.pack(fill="x")
            self.info.bind("<Configure>", lambda ev: self.info.config(wraplength=ev.width))

            self.lista = Lista(self)
            self.lista.pack(fill="both", expand=True)
            self.bind("<MouseWheel>", lambda ev: self.roda(ev, -1 if ev.delta > 0 else 1))
            self.bind("<Button-4>", lambda ev: self.roda(ev, -1))
            self.bind("<Button-5>", lambda ev: self.roda(ev, 1))
            self.bind("<F5>", lambda _: self.atualizar())
            self.protocol("WM_DELETE_WINDOW", self.fechar)
            self.mudou_modo()
            self.atualizar()
            self.after(200, self.escolher)  # pergunta a pasta ao abrir

        def px(self, n):
            return round(n * self.escala)

        def roda(self, ev, n):
            if ev.widget.winfo_toplevel() is self:
                self.lista.rodar(n * 2)

        def report_callback_exception(self, tipo, erro, rastro):
            self.avisar("Algo deu errado", f"{erro}\n\nSe for um arquivo aberto no Excel, feche e tente de novo.")

        # ----- janelas de pergunta e aviso
        def dialogo(self, titulo, texto, botoes, valor=None, oculto=False, pai=None, itens=()):
            """botoes: [(rotulo, resposta, tipo)]. Com campo de texto, a resposta True devolve o texto."""
            pai, px = pai or self, self.px
            j = tk.Toplevel(pai, bg="white", padx=px(24), pady=px(20))
            j.withdraw()
            j.app, j.resposta = self, None
            j.title(titulo)
            j.transient(pai)
            j.resizable(False, False)
            tk.Label(j, text=titulo, bg="white", fg=COR["tinta"], font=self.f_nome, anchor="w").pack(fill="x")
            tk.Label(j, text=texto, bg="white", fg=COR["cinza"], font=self.f_texto, justify="left", anchor="w",
                     wraplength=px(440)).pack(fill="x", pady=(px(6), px(14)))
            if itens:
                q = tk.Frame(j, bg="white")
                q.pack(fill="x", pady=(0, px(14)))
                t = tk.Text(q, font=self.f_texto, bg=COR["fundo"], fg=COR["tinta"], relief="flat", wrap="word",
                            width=1, height=min(12, len(itens) * 2), padx=px(12), pady=px(8), highlightthickness=0)
                barra = Rolagem(q, t.yview)
                barra.pack(side="right", fill="y")
                t.configure(yscrollcommand=barra.set)
                t.pack(side="left", fill="both", expand=True)
                t.tag_configure("n", font=self.f_forte)
                t.tag_configure("d", foreground=COR["cinza"])
                for k, (nome, det) in enumerate(itens):
                    t.insert("end", ("\n" if k else "") + nome, "n")
                    t.insert("end", "\n" + det, "d")
                t.configure(state="disabled")
            campo = None
            if valor is not None:
                moldura = tk.Frame(j, bg="white", highlightthickness=1, highlightbackground=COR["apagado"],
                                   highlightcolor=COR["marca"])
                moldura.pack(fill="x", pady=(0, px(18)))
                campo = tk.Entry(moldura, font=self.f_texto, relief="flat", bg="white", fg=COR["tinta"], width=48,
                                 highlightthickness=0, show="•" if oculto else "", insertbackground=COR["tinta"])
                campo.pack(fill="x", padx=px(10), pady=px(9))
                campo.insert(0, valor)
                campo.select_range(0, "end")
            else:
                tk.Frame(j, bg="white", width=px(440)).pack()

            def responder(r):
                j.resposta = campo.get() if campo and r is True else r
                j.destroy()
            pe = tk.Frame(j, bg="white")
            pe.pack(fill="x")
            feitos = []
            for rotulo, resp, tipo in botoes:
                b = Botao(pe, rotulo, lambda r=resp: responder(r), tipo)
                b.pack(side="right", padx=(px(8), 0))
                feitos.append(b)
            j.bind("<Escape>", lambda _: j.destroy())
            if campo:
                campo.bind("<Return>", lambda _: responder(True))
            j.update_idletasks()
            x = pai.winfo_rootx() + (pai.winfo_width() - j.winfo_reqwidth()) // 2
            y = pai.winfo_rooty() + (pai.winfo_height() - j.winfo_reqheight()) // 3
            j.geometry(f"+{max(0, x)}+{max(0, y)}")
            j.deiconify()
            j.wait_visibility()
            j.grab_set()
            (campo or feitos[-1]).focus_set()
            self.wait_window(j)
            if pai.winfo_exists():
                if pai is not self:
                    pai.grab_set()
                pai.focus_set()
            return j.resposta

        def perguntar(self, titulo, texto, valor="", oculto=False, pai=None):
            return self.dialogo(titulo, texto, [("Salvar" if not oculto else "Continuar", True, "primario"),
                                                ("Cancelar", None, "comum")], valor, oculto, pai)

        def confirmar(self, titulo, texto, sim, pai=None, itens=()):
            """O foco comeca em Cancelar: Enter sem querer nao envia."""
            return bool(self.dialogo(titulo, texto, [(sim, True, "primario"), ("Cancelar", None, "comum")],
                                     pai=pai, itens=itens))

        def avisar(self, titulo, texto, pai=None):
            self.dialogo(titulo, texto, [("OK", True, "primario")], pai=pai)

        # ----- lista
        def escolher(self):
            if self.ocupado:
                return
            ultima = self.cfg["geral"]["pasta"]
            p = filedialog.askdirectory(parent=self, title="Escolha a pasta das notas e boletos", mustexist=True,
                                        initialdir=ultima if Path(ultima).is_dir() else str(Path.home()))
            if p:
                self.raiz = Path(p)
                self.cfg["geral"]["pasta"] = p
                salvar_config(self.cfg)
                self.atualizar()

        def atualizar(self):
            if self.ocupado:
                return
            self.linhas, self.marcados, self.aviso_rodape = {}, set(), ""
            self.l_pasta.config(text=str(self.raiz) if self.raiz else "Nenhuma pasta escolhida")
            envios = []
            if self.raiz:
                self.vazio = ("Nada a enviar", "Não há PDF solto nas pastas das administradoras.")
                try:
                    envios = planejar(self.raiz)
                    de_outros, parados = planejar_outros(self.raiz)
                    envios += de_outros
                    if parados:
                        self.aviso_rodape = (f"Em Outros, {len(parados)} PDF(s) de clientes sem e-mail, sem mexer: "
                                             + ", ".join(a.stem for a in parados[:4])
                                             + ("..." if len(parados) > 4 else "."))
                except (OSError, UnicodeError) as ex:
                    envios = []
                    self.vazio = ("Não consegui ler a pasta", str(ex))
            for n, e in enumerate(envios):
                tom = "erro" if e.bloqueio else "aviso" if e.aviso else "pronto"
                etq = ("Falta e-mail" if e.bloqueio and not e.para else "Bloqueado" if e.bloqueio
                       else "Conferir" if e.aviso else "Pronto")
                txt = "" if etq == "Falta e-mail" else e.bloqueio.replace(" (clique duas vezes)", "") or e.aviso
                self.linhas[n] = {"e": e, "nome": e.titulo, "tom": tom, "etiqueta": etq, "texto": txt, "aberto": True,
                                  "datas": {a: dt.date.fromtimestamp(a.stat().st_mtime) for a in e.arquivos}}
                if tom == "pronto":
                    self.marcados.add(n)
            self.lista.carregar(self.linhas)
            self.resumir()

        def alternar(self, i):
            if self.ocupado or self.linhas[i]["e"].bloqueio:
                return
            self.marcados ^= {i}
            self.lista.desenhar()
            self.resumir()

        def editar_email(self, i):
            e = self.linhas[i]["e"]
            if not self.ocupado and self.pedir_email(e.cliente or e.pasta, cliente=bool(e.cliente)):
                self.atualizar()

        def mudou_modo(self):
            self.cfg["geral"]["modo"] = self.modo.get()
            salvar_config(self.cfg)
            self.l_modo.config(text=EXPLICA[self.modo.get()])
            self.c_modo.desenhar()
            self.resumir()

        def resumir(self, texto=None):
            n = len(self.marcados)
            pdfs = sum(len(self.linhas[i]["e"].arquivos) for i in self.marcados)
            s = "s" if n != 1 else ""
            self.b_enviar.mudar({SIMULAR: "Simular", TESTE: "Enviar teste para mim",
                                 REAL: f"Enviar {n} e-mail{s}" if n else "Enviar"}[self.modo.get()],
                                bool(n) and not self.ocupado)
            self.l_resumo.config(text=texto or (f"{n} e-mail{s} marcado{s}, com {pdfs} PDF{'s' if pdfs != 1 else ''}"
                                                if n else "Nenhum e-mail marcado"))
            self.info.config(text=self.aviso_rodape)

        # ----- cadastros
        def pedir_email(self, pasta, pai=None, cliente=False):
            dados = ler_clientes() if cliente else ler_emails()
            k, nome = (normal(pasta), pasta) if cliente else (chave_pasta(pasta), nome_pasta(pasta))
            atual = dados.get(k, ("", ""))[1]
            while True:
                novo = self.perguntar(f"E-mail de {nome}", "Se houver mais de um, separe por vírgula. "
                                      "Do segundo em diante, vão em cópia.", atual, pai=pai)
                if novo is None:
                    return False
                lista = separar_emails(novo)
                if not lista or emails_validos(lista):
                    break
                self.avisar("Confira o e-mail", "O endereço digitado não parece completo.", pai=pai)
                atual = novo
            dados[k] = (nome, ", ".join(lista))
            if cliente:
                if not lista:
                    del dados[k]
                salvar_clientes(dados)
            else:
                salvar_emails(dados)
            return True

        def cadastro(self):
            if self.ocupado:
                return
            nomes = {k: v[0] for k, v in ler_emails().items()}
            if self.raiz:
                try:
                    nomes.update({chave_pasta(p.name): nome_pasta(p.name) for p in subpastas(self.raiz)})
                except OSError:
                    pass
            px = self.px
            j = self.j_emails = tk.Toplevel(self, bg="white")
            j.app = self
            j.title("E-mails cadastrados")
            j.geometry(f"{px(680)}x{min(px(600), self.winfo_screenheight() - 100)}"
                       f"+{self.winfo_rootx() + px(40)}+{self.winfo_rooty() + px(20)}")
            j.minsize(px(560), px(380))
            j.transient(self)
            topo = tk.Frame(j, bg="white", padx=px(24), pady=px(18))
            topo.pack(fill="x")
            tk.Label(topo, text="E-mails cadastrados", bg="white", fg=COR["tinta"], font=self.f_titulo).pack(anchor="w")
            tk.Label(topo, text="Clique duas vezes para corrigir. Na pasta Outros, o programa procura o nome do cliente "
                     "no nome do arquivo. Para tirar um cliente, apague o e-mail dele.", bg="white", fg=COR["cinza"],
                     font=self.f_texto, wraplength=px(620), justify="left").pack(anchor="w", pady=(px(4), px(12)))
            linha = tk.Frame(topo, bg="white")
            linha.pack(fill="x")
            tk.Label(linha, text="Buscar", bg="white", fg=COR["cinza"], font=self.f_texto).pack(side="left")
            moldura = tk.Frame(linha, bg="white", highlightthickness=1, highlightbackground=COR["apagado"],
                               highlightcolor=COR["marca"])
            moldura.pack(side="left", fill="x", expand=True, padx=(px(10), 0))
            busca = tk.StringVar(j)
            campo = tk.Entry(moldura, textvariable=busca, font=self.f_texto, relief="flat", bg="white",
                             fg=COR["tinta"], highlightthickness=0)
            campo.pack(fill="x", padx=px(10), pady=px(7))
            pe = tk.Frame(j, bg="white", padx=px(24), pady=px(14))
            pe.pack(side="bottom", fill="x")
            meio = tk.Frame(j, bg="white")
            meio.pack(fill="both", expand=True, padx=(px(24), px(8)))
            a = j.arv = ttk.Treeview(meio, columns=("email",), selectmode="browse")
            a.heading("#0", text="Pasta ou cliente", anchor="w")
            a.heading("email", text="E-mail", anchor="w")
            a.column("#0", width=px(240))
            a.column("email", width=px(380))
            barra = Rolagem(meio, a.yview)
            a.configure(yscrollcommand=barra.set)
            barra.pack(side="right", fill="y")
            a.pack(fill="both", expand=True)
            ref = {}

            def encher(*_):
                a.delete(*a.get_children())
                ref.clear()
                d, alvo = ler_emails(), normal(busca.get())
                todos = [(nomes[k], nomes[k], d.get(k, ("", ""))[1], False) for k in sorted(nomes)]
                todos += [(f"Outros: {n}", n, m, True) for _, (n, m) in sorted(ler_clientes().items())]
                for titulo, nome, email, cliente in todos:
                    if alvo in normal(f"{titulo} {email}"):
                        ref[a.insert("", "end", text=titulo, values=(email or "Sem e-mail",))] = (nome, cliente)

            def editar(*_):
                if a.focus() in ref:
                    nome, cliente = ref[a.focus()]
                    if self.pedir_email(nome, pai=j, cliente=cliente):
                        encher()
                        self.atualizar()

            def adicionar():
                nome = self.perguntar("Cliente da pasta Outros", "Digite o nome como aparece no nome do arquivo.", pai=j)
                nome = " ".join((nome or "").split())
                if nome and self.pedir_email(nome, pai=j, cliente=True):
                    encher()
                    self.atualizar()
            j.adicionar = adicionar
            Botao(pe, "Adicionar cliente de Outros", adicionar).pack(side="left")
            Botao(pe, "Fechar", j.destroy, "primario").pack(side="right")
            a.bind("<Double-1>", editar)
            a.bind("<Return>", editar)
            j.bind("<Escape>", lambda _: j.destroy())
            busca.trace_add("write", encher)
            encher()
            j.wait_visibility()
            j.grab_set()
            campo.focus_set()

        def configurar(self):
            if self.ocupado:
                return
            atual = self.cfg["geral"]["remetente"]
            r = self.perguntar("Minha conta do Zoho", "E-mail que vai enviar as notas e os boletos.", atual)
            if r is None:
                return
            r = r.strip()
            if not PADRAO_EMAIL.match(r):
                self.avisar("Confira o e-mail", "O endereço digitado não parece completo.")
                return
            if r != atual or (arquivo_senha().exists() and self.confirmar(
                    "Trocar a senha?", "Já existe uma senha guardada para esta conta. "
                    "Se trocar, ela será pedida no próximo envio.", "Trocar senha")):
                self.senha = ""
                esquecer_senha()
            self.cfg["geral"]["remetente"] = r
            salvar_config(self.cfg)

        # ----- execucao
        def iniciar(self):
            modo = self.modo.get()
            ids = [i for i in self.linhas if i in self.marcados]
            if self.ocupado or not ids:
                return
            if modo != SIMULAR:
                if not self.cfg["geral"]["remetente"]:
                    self.configurar()
                    if not self.cfg["geral"]["remetente"]:
                        return
                remetente = self.cfg["geral"]["remetente"]
                self.senha = self.senha or senha_guardada(remetente)
                if not self.senha:
                    self.senha = self.perguntar("Senha do Zoho", f"Senha de {remetente}. Só desta vez: depois ela fica "
                                                "guardada neste computador.", oculto=True) or ""
                    if not self.senha:
                        return
                    self.senha_nova = True
            if modo == REAL:
                itens = [(self.linhas[i]["nome"], "Só mover" if self.linhas[i]["e"].so_mover
                          else ", ".join(self.linhas[i]["e"].para)) for i in ids]
                n = len(ids)
                if not self.confirmar("Enviar agora?", "Os e-mails vão para os destinatários abaixo.",
                                      f"Enviar {n} e-mail{'s' if n > 1 else ''}", itens=itens):
                    return
            self.ocupado = True
            self.travar(False)
            envios = [self.linhas[i]["e"] for i in ids]
            args = (self.cfg["geral"]["remetente"], self.senha, modo)
            self.certos = self.erros = 0
            self.resumir("Simulando..." if modo == SIMULAR else f"Enviando 0 de {len(ids)}...")

            def rodar():
                try:
                    executar(envios, *args, lambda n, ok, t: self.fila.put((ids[n], ok, t)))
                except Exception as ex:  # noqa: BLE001
                    self.fila.put((ids[0], False, f"Erro inesperado, confira os Enviados do Zoho: {ex}"))
                self.fila.put(None)
            threading.Thread(target=rodar).start()
            self.after(80, self.acompanhar)

        def travar(self, livre):
            for b in (self.b_pasta, self.b_atualizar, self.b_cfg, self.b_emails):
                b.mudar(ativo=livre)
            self.c_modo.ativo = livre
            self.c_modo.desenhar()

        def acompanhar(self):
            mudou = None
            try:
                while True:
                    x = self.fila.get_nowait()
                    if x is None:
                        return self.terminar()
                    i, ok, txt = x
                    mudou = i
                    tom, etq = (("andando", "Aguarde") if ok is None else
                                ("certo", {SIMULAR: "Simulado", TESTE: "Teste enviado"}.get(self.modo.get(), "Enviado"))
                                if ok else ("erro", "Problema"))
                    self.linhas[i].update(tom=tom, etiqueta=etq, texto=txt)
                    if ok is not None:
                        self.certos += ok
                        self.erros += not ok
                        if not ok and "ou a senha" in txt:  # recusada: pedir de novo
                            self.senha = ""
                            esquecer_senha()
            except queue.Empty:
                if mudou is not None:
                    self.lista.desenhar()
                    self.lista.mostrar(mudou)
                    if self.modo.get() != SIMULAR:
                        feitos = sum(self.linhas[i]["texto"] != "Enviando..." and self.linhas[i]["tom"] != "pronto"
                                     for i in self.marcados)
                        self.resumir(f"Enviando {feitos} de {len(self.marcados)}...")
                self.after(80, self.acompanhar)

        def terminar(self):
            self.ocupado = False
            self.travar(True)
            modo, total = self.modo.get(), self.certos + self.erros
            if modo == REAL:
                self.marcados.clear()  # obriga a atualizar antes de repetir
            self.lista.desenhar()
            resumo = (f"Simulação concluída: {total} e-mail(s) conferido(s)" if modo == SIMULAR else
                      f"{self.certos} de {total} e-mail(s) concluído(s) sem erro")
            self.resumir(resumo)
            if modo == SIMULAR:
                return
            if self.senha and self.senha_nova and self.certos:  # so guarda senha que funcionou
                self.senha_nova = False
                if not guardar_senha(self.cfg["geral"]["remetente"], self.senha):
                    self.avisar("Senha não guardada", "Não consegui guardar a senha neste computador. "
                                "Ela será pedida de novo na próxima vez.")
            if self.erros:
                self.avisar("Terminou com problemas", f"{resumo}. Veja os cartões em vermelho.")
            elif modo == TESTE:
                self.avisar("Teste concluído", f"{self.certos} e-mail(s) de teste enviado(s) para você. "
                            "Nenhum arquivo foi movido.")
            else:
                self.avisar("Tudo certo", f"O Zoho aceitou os {self.certos} e-mail(s) e os arquivos foram movidos "
                            f"para {PASTA_DESTINO}.")

        def fechar(self):
            if self.ocupado:
                self.avisar("Aguarde", "O envio ainda está em andamento.")
            else:
                self.destroy()

    return Janela()


if __name__ == "__main__":
    try:
        abrir_janela().mainloop()
    except Exception as ex:  # noqa: BLE001 - sem console, o erro precisa aparecer
        import tkinter.messagebox as mb
        mb.showerror("Envio de notas", f"Não foi possível abrir: {ex}")
