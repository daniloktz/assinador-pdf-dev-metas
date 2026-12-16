"""ASSINADOR PDF DEV METAS — assinador de PDF local.
Licença: AGPL-3.0 (ver LICENSE).

Dois modos:
  - Token A3 (ICP-Brasil): assinatura PAdES com o certificado do token plugado,
    via driver PKCS#11 do SafeNet (eTPKCS11.dll). O PIN é digitado na tela e
    vai direto para o token.
  - OTP (sem certificado): código de 6 dígitos enviado por e-mail (Outlook);
    conferido o código, o PDF recebe carimbo visível e um selo digital local
    (certificado autoassinado), que acusa qualquer alteração posterior.

O original nunca é sobrescrito: sai <nome>_assinado.pdf na mesma pasta.
Várias marcas (em qualquer página) viram várias assinaturas num passo só,
com um único PIN. O carimbo imita o layout do Acrobat (nome grande à esquerda,
"Assinado de forma digital por ... Dados: ..." à direita) com a logo DEV METAS
(alvo vermelho, desenho próprio) clara ao fundo.
Na primeira rodada de um PDF ainda sem assinatura entra, ao final, uma página
"Registro de assinaturas" (documento, SHA-256 do original, quem assinou, como,
onde). Ela é criada ANTES de assinar, então fica protegida pelas assinaturas.
Uso: python assinador.py [arquivo.pdf]   (ou arrastar o PDF sobre o .exe)

Gerar o .exe único (rodar nesta pasta; ~45 MB, quase tudo é o pymupdf):
  python -m PyInstaller --noconfirm --onefile --windowed --name "Assinador PDF DEV METAS"
    --icon devmetas.ico --add-data "devmetas.ico;." --collect-submodules pyhanko
    --collect-submodules pyhanko_certvalidator --collect-data pyhanko --hidden-import win32com.client
    --exclude-module numpy --exclude-module pandas --exclude-module PIL --exclude-module lxml
    --exclude-module pydantic --exclude-module pydantic_core --exclude-module uharfbuzz
    --exclude-module matplotlib --exclude-module fontTools --exclude-module IPython
    --exclude-module openpyxl --distpath . assinador.py
  (caminhos de --icon/--add-data absolutos se usar --specpath fora desta pasta)
"""

import csv
import dataclasses
import datetime as dt
import hashlib
import io
import os
import re
import secrets
import sys
import tempfile
import time
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

import pymupdf
from pyhanko.pdf_utils.incremental_writer import IncrementalPdfFileWriter
from pyhanko.sign import fields, signers
from pyhanko.sign.signers.pdf_byterange import BuildProps
from pyhanko.stamp import StaticStampStyle

# Drivers PKCS#11 conhecidos: usa todos os que existirem no PC.
DLLS_TOKEN = [
    r"C:\Windows\System32\eTPKCS11.dll",   # SafeNet / Thales eToken
    r"C:\Windows\System32\aetpkss1.dll",   # SafeSign (G&D, A.E.T.)
]
LINK_DRIVER = "https://www.ssl.com/pt/como/download-do-safenet-para-certificados-de-assinatura-de-c%C3%B3digo-ev/"
FONTE = r"C:\Windows\Fonts\segoeui.ttf"  # parecida com a Myriad do Acrobat
FONTE_B = r"C:\Windows\Fonts\segoeuib.ttf"
PRODUTO = "ASSINADOR PDF DEV METAS"
VERSAO = "1.0.2"
VERMELHO = (0.78, 0.06, 0.13)
CINZA = (0.35, 0.35, 0.35)
PASTA_APP = os.path.join(os.environ.get("APPDATA", "."), "AssinadorPDF")
SELO_P12 = os.path.join(PASTA_APP, "selo-otp-devmetas.p12")
LOG_CSV = os.path.join(PASTA_APP, "assinaturas.csv")
OTP_VALIDADE = 600  # segundos
OTP_TENTATIVAS = 5


# ---------------------------------------------------------------- utilidades

def sha256(caminho):
    h = hashlib.sha256()
    with open(caminho, "rb") as f:
        for bloco in iter(lambda: f.read(1 << 16), b""):
            h.update(bloco)
    return h.hexdigest()


def destino_livre(origem):
    base, ext = os.path.splitext(origem)
    base = re.sub(r"_assinado(_\d+)?$", "", base)
    alvo, n = f"{base}_assinado{ext}", 2
    while os.path.exists(alvo):
        alvo, n = f"{base}_assinado_{n}{ext}", n + 1
    return alvo


def registrar(linha):
    os.makedirs(PASTA_APP, exist_ok=True)
    novo = not os.path.exists(LOG_CSV)
    with open(LOG_CSV, "a", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f, delimiter=";")
        if novo:
            w.writerow(["quando", "modo", "assinante", "email", "original", "sha256_original", "assinado"])
        w.writerow(linha)


def data_adobe():
    """2026.12.08 17:34:30 -03'00' (formato do Acrobat)."""
    agora = dt.datetime.now().astimezone()
    off = agora.strftime("%z")
    return agora.strftime("%Y.%m.%d %H:%M:%S ") + f"{off[:3]}'{off[3:]}'"


def _encaixar(page, rect, texto, maximo):
    """Maior fonte (até `maximo`) em que o texto cabe; centraliza na vertical."""
    teste = pymupdf.open().new_page(width=page.rect.width, height=page.rect.height)
    fs = maximo
    while fs > 3:
        sobra = teste.insert_textbox(rect, texto, fontsize=fs, fontname="seg", fontfile=FONTE, lineheight=1.1)
        if sobra >= 0:
            break
        fs -= 0.5
    r = pymupdf.Rect(rect.x0, rect.y0 + max(sobra, 0) / 2, rect.x1, rect.y1)
    page.insert_textbox(r, texto, fontsize=fs, fontname="seg", fontfile=FONTE, lineheight=1.1)


def logo(page, centro, raio, opacidade=1.0):
    """Logo DEV METAS: alvo (anéis + centro) com um visto saindo do centro. Desenho próprio."""
    c = pymupdf.Point(centro)
    w = max(raio * 0.16, 0.6)
    for r in (raio, raio * 0.62):
        page.draw_circle(c, r, color=VERMELHO, width=w, stroke_opacity=opacidade)
    page.draw_circle(c, raio * 0.24, color=VERMELHO, fill=VERMELHO,
                     stroke_opacity=opacidade, fill_opacity=opacidade)
    pts = [c + (-raio * 0.15, raio * 0.02), c + (raio * 0.12, raio * 0.3), c + (raio * 1.05, -raio * 0.75)]
    page.draw_polyline(pts, color=(1, 1, 1), width=w * 2.6, stroke_opacity=opacidade, lineCap=1, lineJoin=1)
    page.draw_polyline(pts, color=VERMELHO, width=w * 1.4, stroke_opacity=opacidade, lineCap=1, lineJoin=1)


def carimbo(caixa, esquerda, direita, pasta):
    """StaticStampStyle com o desenho no tamanho exato da caixa.

    O pyHanko só lê o PDF do carimbo na hora de assinar: `pasta` vive até lá.
    """
    larg, alt = abs(caixa[2] - caixa[0]), abs(caixa[3] - caixa[1])
    doc = pymupdf.open()
    page = doc.new_page(width=larg, height=alt)
    m = min(2, alt * 0.05)
    logo(page, (larg * 0.5, alt * 0.5), min(larg, alt) * 0.36, opacidade=0.16)  # marca-d'água
    _encaixar(page, pymupdf.Rect(m, m, larg * 0.5 - m, alt - m), esquerda, 22)
    _encaixar(page, pymupdf.Rect(larg * 0.5 + m, m, larg - m, alt - m), direita, 11)
    doc.subset_fonts()  # só as letras usadas: fonte inteira = ~1 MB por carimbo
    tmp = os.path.join(pasta, f"carimbo_{secrets.token_hex(4)}.pdf")
    doc.save(tmp, garbage=3, deflate=True)
    return StaticStampStyle.from_pdf_file(tmp, border_width=0)


def _bloco(page, y, rotulo, valor, larg_rot=120, x0=56):
    """Linha 'rótulo: valor' com quebra; devolve o próximo y."""
    x1 = page.rect.width - 56 - (x0 - 56)
    page.insert_text((x0, y + 10), rotulo, fontsize=9, fontname="segb", fontfile=FONTE_B, color=CINZA)
    caixa = pymupdf.Rect(x0 + larg_rot, y, x1, y + 200)
    sobra = page.insert_textbox(caixa, valor, fontsize=9.5, fontname="seg", fontfile=FONTE)
    return y + (200 - sobra) + 4


def _titulo(page, y, texto):
    page.insert_text((56, y + 14), texto, fontsize=12, fontname="segb", fontfile=FONTE_B, color=VERMELHO)
    page.draw_line((56, y + 20), (page.rect.width - 56, y + 20), color=VERMELHO, width=0.6)
    return y + 30


FMT_DATA = "%d/%m/%Y %H:%M:%S (UTC%z)"


def linhas_icp(cert):
    """Linhas do quadro para certificado ICP-Brasil (asn1crypto)."""
    validade = cert["tbs_certificate"]["validity"]["not_after"].native
    return [
        ("Tipo", "Assinatura digital com certificado ICP-Brasil"),
        ("Certificado", cert.subject.native.get("common_name", "")),
        ("Emitido por", cert.issuer.native.get("common_name", "")),
        ("Nº de série", format(cert.serial_number, "X")),
        ("Válido até", validade.strftime("%d/%m/%Y")),
    ]


def linhas_otp(email):
    return [
        ("Tipo", "Assinatura eletrônica com código de uso único (OTP)"),
        ("E-mail", email),
        ("Autenticação", "Código de 6 dígitos enviado ao e-mail e conferido"),
        ("Selo", "Selo digital " + PRODUTO),
    ]


def _pagina_registro(doc, ident, rodape):
    page = doc.new_page(width=595, height=842)
    W = page.rect.width
    page.draw_rect(pymupdf.Rect(0, 0, W, 6), color=None, fill=VERMELHO)
    logo(page, (78, 62), 20)
    page.insert_text((108, 60), "DEV METAS", fontsize=20, fontname="segb", fontfile=FONTE_B, color=VERMELHO)
    page.insert_text((109, 78), "Registro de assinaturas", fontsize=11, fontname="seg", fontfile=FONTE, color=CINZA)
    page.insert_text((W - 200, 60), "ID do registro", fontsize=8, fontname="seg", fontfile=FONTE, color=CINZA)
    page.insert_text((W - 200, 74), ident, fontsize=11, fontname="segb", fontfile=FONTE_B)
    page.draw_line((56, 790), (W - 56, 790), color=(0.85, 0.85, 0.85), width=0.6)
    logo(page, (66, 806), 7)
    page.insert_text((80, 809), PRODUTO, fontsize=8, fontname="segb", fontfile=FONTE_B, color=VERMELHO)
    page.insert_textbox(pymupdf.Rect(230, 797, W - 56, 830), rodape,
                        fontsize=7, fontname="seg", fontfile=FONTE, color=CINZA, align=2)
    return page, 108


def desenhar_registro(doc, documento, assinantes, rodape):
    """Acrescenta a(s) página(s) de registro em `doc`.

    documento: [(rótulo, valor)]; assinantes: [{"nome","icp","linhas","quando","paginas","campos"}].
    Quadros que não cabem vão para página nova.
    """
    ident = secrets.token_hex(8).upper()
    ident = "-".join(ident[i:i + 4] for i in range(0, 16, 4))
    page, y = _pagina_registro(doc, ident, rodape)
    W = page.rect.width
    y = _titulo(page, y, "Documento")
    for rot, val in documento:
        y = _bloco(page, y, rot, val, larg_rot=140)
    y = _titulo(page, y + 10, f"Assinaturas ({len(assinantes)})")
    for a in assinantes:
        if y + 40 + 20 * (len(a["linhas"]) + 2) > 770:
            page, y = _pagina_registro(doc, ident, rodape)
            y = _titulo(page, y, "Assinaturas (continuação)")
        card = pymupdf.Rect(56, y, W - 56, y)
        page.insert_text((70, y + 22), a["nome"], fontsize=12, fontname="segb", fontfile=FONTE_B)
        y += 32
        for rot, val in a["linhas"]:
            y = _bloco(page, y, rot, val, larg_rot=124, x0=72)
        y = _bloco(page, y, "Assinou em", a["quando"].strftime(FMT_DATA), larg_rot=124, x0=72)
        pags = ", ".join(map(str, sorted(a["paginas"])))
        y = _bloco(page, y, "Campos assinados", f"{a['campos']} campo(s), página(s) {pags}", larg_rot=124, x0=72)
        card.y1 = y + 6
        page.draw_rect(card, color=(0.85, 0.85, 0.85), width=0.8)
        page.draw_rect(pymupdf.Rect(card.x0, card.y0, card.x0 + 4, card.y1), color=None, fill=VERMELHO)
        y = card.y1 + 12

    passos = ["Abra o PDF assinado no Adobe Acrobat Reader e veja o painel Assinaturas: cada campo "
              "assinado aparece com o nome do assinante e indica se o documento foi alterado depois."]
    if any(a["icp"] for a in assinantes):
        passos.append("Assinaturas com certificado ICP-Brasil também podem ser conferidas no validador "
                      "oficial do ITI, validar.iti.gov.br, enviando o arquivo assinado.")
    if not all(a["icp"] for a in assinantes):
        passos.append("Assinaturas eletrônicas (OTP): a identidade foi confirmada por código de uso único "
                      "enviado ao e-mail informado. O selo digital acusa qualquer alteração posterior.")
    passos.append("Para conferir se é o mesmo arquivo, calcule o SHA-256 dele e compare com o valor acima.")
    texto = "\n".join(f"{i}. {p}" for i, p in enumerate(passos, 1))
    if y + 140 > 770:
        page, y = _pagina_registro(doc, ident, rodape)
    y = _titulo(page, y + 6, "Como verificar")
    page.insert_textbox(pymupdf.Rect(56, y, W - 56, y + 160), texto, fontsize=9.5,
                        fontname="seg", fontfile=FONTE, lineheight=1.3)


def com_registro(pdf, nome_arquivo, hash_original, assinante, marcas):
    """1ª rodada: acrescenta o registro ao final do próprio PDF (ainda sem assinatura)."""
    doc = pymupdf.open(stream=pdf, filetype="pdf")
    agora = dt.datetime.now().astimezone()
    a = dict(assinante, quando=agora, paginas={p + 1 for p, _ in marcas}, campos=len(marcas))
    desenhar_registro(doc, [
        ("Arquivo", nome_arquivo),
        ("Páginas", f"{len(doc)} do documento + página(s) de registro"),
        ("SHA-256 do original", hash_original),
        ("Registro gerado em", agora.strftime(FMT_DATA)),
    ], [a], "Esta página faz parte do documento e está coberta pelas assinaturas digitais: "
            "qualquer alteração nela ou no documento invalida as assinaturas.")
    doc.subset_fonts()
    return io.BytesIO(doc.tobytes(garbage=3, deflate=True))


def assinantes_do_pdf(pdf):
    """Lê todas as assinaturas do PDF e agrupa por assinante (certificado, ou nome+e-mail no OTP)."""
    import logging
    from pyhanko.pdf_utils.reader import PdfFileReader
    from pyhanko.sign.validation import validate_pdf_signature

    logging.getLogger("pyhanko").setLevel(logging.CRITICAL)  # selo OTP é autoassinado: não é erro aqui
    with pymupdf.open(stream=pdf, filetype="pdf") as d:
        pagina_do_campo = {w.field_name: p.number + 1 for p in d
                           for w in p.widgets(types=[pymupdf.PDF_WIDGET_TYPE_SIGNATURE])}
    grupos = {}
    for s in PdfFileReader(io.BytesIO(pdf), strict=False).embedded_signatures:
        cert, so = s.signer_cert, s.sig_object
        icp = cert.issuer != cert.subject
        email = str(so.get("/ContactInfo", ""))
        if icp:
            chave = ("icp", cert.issuer.sha256, cert.serial_number)
            nome = cert.subject.native.get("common_name", "").split(":")[0]
            linhas = linhas_icp(cert)
        else:
            nome = str(so.get("/Name", "")) or "Assinante"
            chave, linhas = ("otp", nome, email), linhas_otp(email)
        try:
            intacta = validate_pdf_signature(s).intact
        except Exception:
            intacta = False
        g = grupos.setdefault(chave, {"nome": nome, "icp": icp, "linhas": linhas, "quando": None,
                                      "paginas": set(), "campos": 0, "intacta": True})
        quando = (s.self_reported_timestamp or dt.datetime.now()).astimezone()
        g["quando"] = min(filter(None, (g["quando"], quando)))
        g["paginas"].add(pagina_do_campo.get(s.field_name, 0))
        g["campos"] += 1
        g["intacta"] &= intacta
    for g in grupos.values():
        g["linhas"] = g["linhas"] + [("Situação", "Íntegra: o conteúdo assinado não foi alterado"
                                      if g["intacta"] else "ATENÇÃO: conteúdo alterado após a assinatura")]
    return sorted(grupos.values(), key=lambda g: g["quando"])


def registro_avulso(assinado):
    """PDF separado <assinado>_registro.pdf com todos os assinantes. Devolve o caminho."""
    with open(assinado, "rb") as f:
        pdf = f.read()
    with pymupdf.open(stream=pdf, filetype="pdf") as d:
        n = len(d)
    agora = dt.datetime.now().astimezone()
    doc = pymupdf.open()
    desenhar_registro(doc, [
        ("Arquivo assinado", os.path.basename(assinado)),
        ("Páginas", str(n)),
        ("SHA-256 do arquivo assinado", hashlib.sha256(pdf).hexdigest()),
        ("Registro gerado em", agora.strftime(FMT_DATA)),
    ], assinantes_do_pdf(pdf),
        "Registro avulso, gerado a partir das assinaturas do arquivo acima. "
        "Confira o SHA-256 contra o arquivo assinado.")
    doc.subset_fonts()
    saida = os.path.splitext(assinado)[0] + "_registro.pdf"
    doc.save(saida, garbage=3, deflate=True)
    return saida


def ja_assinado(pdf):
    """True se o PDF já tem assinatura (aí não dá para acrescentar página sem quebrar a anterior)."""
    with pymupdf.open(stream=pdf, filetype="pdf") as d:
        return d.get_sigflags() > 0


def assinar(origem, destino, marcas, signer, meta, textos, assinante):
    """Uma assinatura por marca (pagina, caixa PDF), em sequência, e grava `destino`.

    textos() -> (texto_esquerda, texto_direita), chamado a cada marca (hora atual).
    assinante: {"nome", "icp", "linhas": [(rótulo, valor)]} para a página de registro.
    PDF sem assinatura: registro entra como última página (antes de assinar) e devolve None.
    PDF já assinado: página nova quebraria as anteriores, então o registro de TODOS os
    assinantes sai separado em <destino>_registro.pdf; devolve esse caminho.
    """
    with open(origem, "rb") as f:
        bruto = f.read()
    ja = ja_assinado(bruto)
    atual = (io.BytesIO(bruto) if ja else
             com_registro(bruto, os.path.basename(origem), hashlib.sha256(bruto).hexdigest(), assinante, marcas))
    with tempfile.TemporaryDirectory() as pasta:
        for pagina, caixa in marcas:
            atual = _uma(atual, pagina, caixa, signer, meta, textos, pasta)
    with open(destino, "wb") as f:
        f.write(atual.getvalue())
    return registro_avulso(destino) if ja else None


def _uma(atual, pagina, caixa, signer, meta, textos, pasta):
    campo = "Assinatura_" + dt.datetime.now().strftime("%Y%m%d%H%M%S_") + secrets.token_hex(2)
    w = IncrementalPdfFileWriter(atual, strict=False)
    fields.append_signature_field(w, fields.SigFieldSpec(campo, on_page=pagina, box=caixa))
    pdf_signer = signers.PdfSigner(dataclasses.replace(  # app_build_props: "criada usando ..." no Acrobat
        meta, field_name=campo, app_build_props=BuildProps(name=PRODUTO, revision=VERSAO)), signer=signer,
                                   stamp_style=carimbo(caixa, *textos(), pasta))
    saida = io.BytesIO()
    pdf_signer.sign_pdf(w, output=saida)
    return saida


# ---------------------------------------------------------------- token A3

def tokens_presentes():
    """[(rotulo_token, cert_id, nome_titular, dll)] dos tokens plugados."""
    import pkcs11
    from asn1crypto import x509
    from pkcs11 import Attribute, ObjectClass

    dlls = [d for d in DLLS_TOKEN if os.path.exists(d)]
    if not dlls:
        raise SemDriver("driver do token não instalado neste PC")
    achados = []
    for dll in dlls:
        try:
            slots = pkcs11.lib(dll).get_slots(token_present=True)
        except (OSError, pkcs11.PKCS11Error):
            continue
        for slot in slots:
            try:  # um leitor ocupado/travado não pode esconder os outros
                tok = slot.get_token()
                with tok.open() as s:
                    for obj in s.get_objects({Attribute.CLASS: ObjectClass.CERTIFICATE}):
                        cert = x509.Certificate.load(obj[Attribute.VALUE])
                        cn = cert.subject.native.get("common_name", tok.label)
                        achados.append((tok.label, obj[Attribute.ID], cn, dll))
            except pkcs11.PKCS11Error:
                continue
    return achados


class SemDriver(RuntimeError):
    pass


def assinar_token(origem, destino, marcas, rotulo, cert_id, pin, dll):
    from pyhanko.config.pkcs11 import TokenCriteria
    from pyhanko.sign.pkcs11 import PKCS11Signer, open_pkcs11_session

    sessao = open_pkcs11_session(dll, token_criteria=TokenCriteria(label=rotulo), user_pin=pin)
    try:
        # eToken antigo só tem RSA_PKCS cru (sem SHA256_RSA_PKCS): hash no PC, token só assina
        signer = PKCS11Signer(sessao, cert_id=cert_id, key_id=cert_id, use_raw_mechanism=True)
        cn = signer.signing_cert.subject.native.get("common_name", "")
        meta = signers.PdfSignatureMetadata(field_name="x", name=cn)
        assinante = {"nome": cn.split(":")[0], "icp": True, "linhas": linhas_icp(signer.signing_cert)}
        avulso = assinar(origem, destino, marcas, signer, meta,
                         lambda: (cn, f"Assinado de forma digital por {cn}\nDados: {data_adobe()}"), assinante)
        return cn, avulso
    finally:
        sessao.close()


# ---------------------------------------------------------------- OTP

def selo_local():
    """Certificado autoassinado deste PC, criado na primeira vez."""
    if not os.path.exists(SELO_P12):
        from cryptography import x509
        from cryptography.hazmat.primitives import hashes, serialization
        from cryptography.hazmat.primitives.asymmetric import rsa
        from cryptography.x509.oid import NameOID

        os.makedirs(PASTA_APP, exist_ok=True)
        chave = rsa.generate_private_key(public_exponent=65537, key_size=2048)
        nome = x509.Name([
            x509.NameAttribute(NameOID.COMMON_NAME, "Selo OTP - " + PRODUTO),
            x509.NameAttribute(NameOID.ORGANIZATION_NAME, "DEV METAS"),
        ])
        agora = dt.datetime.now(dt.timezone.utc)
        cert = (x509.CertificateBuilder().subject_name(nome).issuer_name(nome)
                .public_key(chave.public_key()).serial_number(x509.random_serial_number())
                .not_valid_before(agora).not_valid_after(agora + dt.timedelta(days=3650))
                .sign(chave, hashes.SHA256()))
        from cryptography.hazmat.primitives.serialization import pkcs12
        with open(SELO_P12, "wb") as f:
            f.write(pkcs12.serialize_key_and_certificates(
                b"selo", chave, cert, None, serialization.NoEncryption()))
    return signers.SimpleSigner.load_pkcs12(SELO_P12, passphrase=None)


def enviar_otp(email, nome, codigo, arquivo):
    import win32com.client
    outlook = win32com.client.Dispatch("Outlook.Application")
    msg = outlook.CreateItem(0)
    msg.To = email
    msg.Subject = f"Código de assinatura: {codigo}"
    msg.Body = (f"{nome},\n\nSeu código para assinar o documento \"{os.path.basename(arquivo)}\" é:\n\n"
                f"    {codigo}\n\nVale por {OTP_VALIDADE // 60} minutos. Se não foi você, ignore.\n")
    msg.Send()


def assinar_otp(origem, destino, marcas, nome, email, hash_original):
    meta = signers.PdfSignatureMetadata(
        field_name="x", reason=f"Assinatura eletrônica com código OTP. SHA-256 original: {hash_original}",
        name=nome, contact_info=email)
    assinante = {"nome": nome, "icp": False, "linhas": linhas_otp(email)}
    return assinar(origem, destino, marcas, selo_local(), meta,
                   lambda: (nome, f"Assinado eletronicamente por {nome}\n{email}\n"
                                  f"Código OTP conferido\nDados: {data_adobe()}"), assinante)


# ---------------------------------------------------------------- tela

class App(tk.Tk):
    LARG_MAX = 900

    def __init__(self, arquivo=None):
        super().__init__()
        self.title(PRODUTO)
        try:  # no .exe o ícone vem empacotado em sys._MEIPASS
            self.iconbitmap(os.path.join(getattr(sys, "_MEIPASS", os.path.dirname(__file__)), "devmetas.ico"))
        except tk.TclError:
            pass
        self.geometry("1280x900")
        self.doc = self.arquivo = None
        self.pag = 0
        self.caixa_tela = None  # retângulo sendo arrastado, em pixels do canvas
        self.marcas = []  # [(pagina, (x0,y0,x1,y1) no espaço do PDF)]
        self.otp = None  # (codigo, emitido_em, email)
        self.tentativas = 0
        self.tokens = []
        self.sem_driver = False

        topo = ttk.Frame(self, padding=6)
        topo.pack(fill="x")
        ttk.Button(topo, text="Abrir PDF…", command=self.abrir).pack(side="left")
        ttk.Button(topo, text="◀", width=3, command=lambda: self.ir(-1)).pack(side="left", padx=(12, 0))
        self.lbl_pag = ttk.Label(topo, text="—")
        self.lbl_pag.pack(side="left", padx=6)
        ttk.Button(topo, text="▶", width=3, command=lambda: self.ir(1)).pack(side="left")
        self.lbl_arq = ttk.Label(topo, text="Nenhum arquivo")
        self.lbl_arq.pack(side="left", padx=12)

        corpo = ttk.Frame(self)
        corpo.pack(fill="both", expand=True)
        self.canvas = tk.Canvas(corpo, bg="#666", cursor="crosshair")
        self.canvas.pack(side="left", fill="both", expand=True)
        self.canvas.bind("<ButtonPress-1>", self.ini_caixa)
        self.canvas.bind("<B1-Motion>", self.arrasta_caixa)
        self.canvas.bind("<ButtonRelease-1>", self.fim_caixa)
        self.canvas.bind("<ButtonPress-3>", self.apagar_marca)
        self.canvas.bind("<MouseWheel>", lambda e: self.ir(-1 if e.delta > 0 else 1))
        self.bind("<Prior>", lambda e: self.ir(-1))  # Page Up
        self.bind("<Next>", lambda e: self.ir(1))    # Page Down
        # ttk.Button só responde a Espaço: Enter também aciona o botão em foco
        self.bind_class("TButton", "<Return>", lambda e: e.widget.invoke())
        self.bind_class("TButton", "<KP_Enter>", lambda e: e.widget.invoke())

        lado = ttk.Frame(corpo, padding=10, width=330)
        lado.pack(side="right", fill="y")
        lado.pack_propagate(False)
        ttk.Label(lado, text="1. Arraste na página o retângulo de cada assinatura. Pode marcar "
                             "várias, em qualquer página. Botão direito apaga uma marca.",
                  wraplength=300).pack(anchor="w")
        linha = ttk.Frame(lado)
        linha.pack(fill="x", pady=4)
        self.lbl_marcas = ttk.Label(linha, text="0 marcas")
        self.lbl_marcas.pack(side="left")
        ttk.Button(linha, text="Limpar marcas", command=self.limpar_marcas).pack(side="right")
        ttk.Label(lado, text="2. Modo:").pack(anchor="w", pady=(12, 0))
        self.modo = tk.StringVar(value="token")
        ttk.Radiobutton(lado, text="Certificado no token (ICP-Brasil)", variable=self.modo,
                        value="token", command=self.troca_modo).pack(anchor="w")
        ttk.Radiobutton(lado, text="OTP por e-mail (sem certificado)", variable=self.modo,
                        value="otp", command=self.troca_modo).pack(anchor="w")

        self.f_token = ttk.LabelFrame(lado, text="Token", padding=6)
        self.cb_token = ttk.Combobox(self.f_token, state="readonly", width=40)
        self.cb_token.pack(fill="x")
        ttk.Button(self.f_token, text="Recarregar tokens", command=self.carregar_tokens).pack(anchor="w", pady=4)
        ttk.Label(self.f_token, text="PIN do token:").pack(anchor="w")
        self.pin = ttk.Entry(self.f_token, show="•")
        self.pin.pack(fill="x")
        self.pin.bind("<Return>", lambda e: self.executar())

        self.f_otp = ttk.LabelFrame(lado, text="OTP", padding=6)
        ttk.Label(self.f_otp, text="Nome do assinante:").pack(anchor="w")
        self.nome = ttk.Entry(self.f_otp)
        self.nome.pack(fill="x")
        ttk.Label(self.f_otp, text="E-mail do assinante:").pack(anchor="w")
        self.email = ttk.Entry(self.f_otp)
        self.email.pack(fill="x")
        self.email.bind("<Return>", lambda e: self.mandar_codigo())
        ttk.Button(self.f_otp, text="Enviar código", command=self.mandar_codigo).pack(anchor="w", pady=4)
        ttk.Label(self.f_otp, text="Código recebido:").pack(anchor="w")
        self.codigo = ttk.Entry(self.f_otp)
        self.codigo.pack(fill="x")
        self.codigo.bind("<Return>", lambda e: self.executar())

        self.btn = ttk.Button(lado, text="Assinar", command=self.executar)
        self.status = ttk.Label(lado, text="", wraplength=300, foreground="#064")
        self.f_driver = ttk.Frame(lado)  # aparece só quando falta o driver do token
        ttk.Label(self.f_driver, wraplength=300, foreground="#a00", text=(
            "Este computador não tem o driver do token.\n"
            "1. Desplugue o token.\n2. Baixe e instale o SafeNet Authentication Client "
            "(versão Windows 64 bits).\n3. Reinicie o computador e plugue o token.\n"
            "Token de outra marca: peça o driver à certificadora que emitiu o certificado."
        )).pack(anchor="w")
        ttk.Button(self.f_driver, text="Baixar o driver SafeNet",
                   command=lambda: __import__("webbrowser").open(LINK_DRIVER)).pack(anchor="w", pady=4)
        self.troca_modo()
        self.carregar_tokens()
        if arquivo:
            self.abrir(arquivo)

    # ---- PDF na tela
    def abrir(self, caminho=None):
        caminho = caminho or filedialog.askopenfilename(filetypes=[("PDF", "*.pdf")])
        if not caminho:
            return
        with open(caminho, "rb") as f:  # em memória: não trava o arquivo
            self.doc = pymupdf.open(stream=f.read(), filetype="pdf")
        self.arquivo, self.pag, self.caixa_tela, self.marcas = caminho, 0, None, []
        self.lbl_arq.config(text=caminho)
        self.desenhar()

    def ir(self, passo):
        if self.doc and 0 <= self.pag + passo < len(self.doc):
            self.pag += passo
            self.desenhar()

    def desenhar(self):
        page = self.doc[self.pag]
        self.escala = min(self.LARG_MAX / page.rect.width, 820 / page.rect.height)
        pix = page.get_pixmap(matrix=pymupdf.Matrix(self.escala, self.escala))
        self.img = tk.PhotoImage(data=pix.tobytes("ppm"))
        self.canvas.delete("all")
        self.canvas.create_image(0, 0, image=self.img, anchor="nw")
        self.lbl_pag.config(text=f"{self.pag + 1}/{len(self.doc)}")
        mat = self.doc[self.pag].transformation_matrix
        for pag, caixa in self.marcas:
            if pag == self.pag:
                r = (pymupdf.Rect(caixa) * mat) * self.escala
                self.canvas.create_rectangle(*r, outline="#d00", width=2, fill="#fdd", stipple="gray25")
        n = len(self.marcas)
        paginas = len({p for p, _ in self.marcas})
        self.lbl_marcas.config(text=f"{n} marca{'s' * (n != 1)} em {paginas} página{'s' * (paginas != 1)}")

    def ini_caixa(self, e):
        if self.doc:
            self.caixa_tela = (e.x, e.y, e.x, e.y)

    def arrasta_caixa(self, e):
        if self.caixa_tela:
            x0, y0 = self.caixa_tela[:2]
            self.caixa_tela = (x0, y0, e.x, e.y)
            self.canvas.delete("caixa")
            self.canvas.create_rectangle(x0, y0, e.x, e.y, outline="#d00", width=2, tags="caixa")

    def fim_caixa(self, _e):
        c, self.caixa_tela = self.caixa_tela, None
        if c and abs(c[2] - c[0]) >= 20 and abs(c[3] - c[1]) >= 10:
            self.marcas.append((self.pag, self.caixa_pdf(c)))
        self.desenhar()

    def apagar_marca(self, e):
        if not self.doc:
            return
        ponto = pymupdf.Point(e.x, e.y) / self.escala * ~self.doc[self.pag].transformation_matrix
        for i in range(len(self.marcas) - 1, -1, -1):
            pag, caixa = self.marcas[i]
            if pag == self.pag and ponto in pymupdf.Rect(caixa):
                del self.marcas[i]
                return self.desenhar()

    def limpar_marcas(self):
        self.marcas = []
        if self.doc:
            self.desenhar()

    def caixa_pdf(self, tela):
        """Retângulo da tela -> coordenadas do PDF (trata rotação e cropbox)."""
        x0, y0, x1, y1 = tela
        r = pymupdf.Rect(min(x0, x1), min(y0, y1), max(x0, x1), max(y0, y1)) / self.escala
        r = r * ~self.doc[self.pag].transformation_matrix  # tela(MuPDF) -> espaço do PDF
        r.normalize()
        return (r.x0, r.y0, r.x1, r.y1)

    # ---- modos
    def troca_modo(self):
        for f in (self.f_token, self.f_otp, self.btn, self.status, self.f_driver):
            f.pack_forget()
        token = self.modo.get() == "token"
        (self.f_token if token else self.f_otp).pack(fill="x", pady=10)
        self.btn.pack(fill="x", pady=(10, 4))
        self.status.pack(anchor="w")
        if token and self.sem_driver:
            self.f_driver.pack(fill="x", pady=10)

    def carregar_tokens(self, auto=False):
        """Lê os tokens. Sem token, tenta de novo sozinho a cada 3 s (plugou depois de abrir)."""
        erro = ""
        self.sem_driver = False
        try:
            self.tokens = tokens_presentes()
        except SemDriver:
            self.tokens, self.sem_driver = [], True
        except Exception as exc:
            self.tokens, erro = [], f"{type(exc).__name__}: {exc}"
        self.troca_modo()
        if self.tokens:
            self.cb_token["values"] = [t[2] for t in self.tokens]
            if not auto or self.cb_token.current() < 0 or self.cb_token.get().startswith("("):
                self.cb_token.current(0)
            if self.status.cget("text").startswith("Token"):
                self.status.config(text="")
            return
        self.cb_token["values"] = ["(nenhum token encontrado: plugue o token)"]
        self.cb_token.current(0)
        if self.modo.get() == "token":
            self.status.config(text="Token não encontrado" + (f" — {erro}" if erro else
                                ". Procurando de novo a cada 3 s…"))
        if self.sem_driver:
            self.status.config(text="")
            return  # sem driver não adianta insistir; após instalar, reinicia o PC
        self.after(3000, lambda: self.carregar_tokens(auto=True))

    def mandar_codigo(self):
        nome, email = self.nome.get().strip(), self.email.get().strip()
        if not nome or not re.fullmatch(r"[^@\s]+@[^@\s]+\.[^@\s]+", email):
            return messagebox.showwarning("OTP", "Informe nome e e-mail válidos.")
        if not self.arquivo:
            return messagebox.showwarning("OTP", "Abra o PDF primeiro.")
        codigo = f"{secrets.randbelow(10**6):06d}"
        try:
            enviar_otp(email, nome, codigo, self.arquivo)
        except Exception as exc:
            return messagebox.showerror("OTP", f"Outlook não enviou o e-mail:\n{exc}")
        self.otp, self.tentativas = (codigo, time.time(), email), 0
        self.status.config(text=f"Código enviado para {email}.")

    def codigo_ok(self):
        if not self.otp:
            messagebox.showwarning("OTP", "Envie o código primeiro.")
            return False
        codigo, emitido, email = self.otp
        if email != self.email.get().strip() or time.time() - emitido > OTP_VALIDADE:
            self.otp = None
            messagebox.showwarning("OTP", "Código vencido ou e-mail trocado. Envie outro.")
            return False
        self.tentativas += 1
        if not secrets.compare_digest(self.codigo.get().strip(), codigo):
            if self.tentativas >= OTP_TENTATIVAS:
                self.otp = None
            messagebox.showerror("OTP", "Código errado.")
            return False
        self.otp = None  # uso único
        return True

    # ---- assinar
    def executar(self):
        if not self.arquivo:
            return messagebox.showwarning("Assinar", "Abra um PDF.")
        if not self.marcas:
            return messagebox.showwarning("Assinar", "Arraste na página o retângulo de cada assinatura.")
        destino, h = destino_livre(self.arquivo), sha256(self.arquivo)
        marcas = sorted(self.marcas)
        self.config(cursor="watch")
        self.update()
        try:
            if self.modo.get() == "token":
                if not self.tokens:
                    raise RuntimeError("Nenhum token plugado.")
                rotulo, cert_id, _, dll = self.tokens[self.cb_token.current()]
                pin = self.pin.get()
                if not pin:
                    raise RuntimeError("Digite o PIN do token.")
                nome, avulso = assinar_token(self.arquivo, destino, marcas, rotulo, cert_id, pin, dll)
                email = ""
            else:
                if not self.codigo_ok():
                    return
                nome, email = self.nome.get().strip(), self.email.get().strip()
                avulso = assinar_otp(self.arquivo, destino, marcas, nome, email, h)
        except Exception as exc:
            if os.path.exists(destino):  # nome novo, criado por esta tentativa
                os.remove(destino)
            tipo = type(exc).__name__
            dica = {"PinIncorrect": "PIN errado. Atenção: poucas tentativas bloqueiam o token.",
                    "PinLocked": "Token bloqueado por PIN errado. Desbloqueie no SafeNet Authentication Client.",
                    "PinLenRange": "PIN com tamanho inválido."}.get(tipo, "")
            return messagebox.showerror("Assinar", f"Falhou: {tipo}\n{exc}\n{dica}".strip())
        finally:
            self.pin.delete(0, "end")
            self.config(cursor="")
        registrar([dt.datetime.now().isoformat(timespec="seconds"), self.modo.get(), nome, email,
                   self.arquivo, h, destino])
        obs = (f"PDF já tinha assinatura: registro com todos os assinantes em\n{avulso}" if avulso
               else "Página de registro adicionada ao final.")
        self.status.config(text=f"{len(marcas)} assinatura(s) de {nome}:\n{destino}\n{obs}")
        if messagebox.askyesno("Assinado", f"{len(marcas)} assinatura(s). Gerado:\n{destino}\n\nAbrir o assinado nesta tela para assinar de novo?"):
            self.abrir(destino)


if __name__ == "__main__":
    App(sys.argv[1] if len(sys.argv) > 1 else None).mainloop()
