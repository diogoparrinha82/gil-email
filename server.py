"""Gil · conector de email (IMAP) para a Central da Claudya.

Lê, procura e cria rascunhos numa caixa IMAP (por exemplo o email da GoDaddy).
Nunca envia: não há nenhuma ferramenta de envio.

Variáveis de ambiente:
  EMAIL_USER       endereço da caixa (ex.: info@claudyamoreira.com)
  EMAIL_PASSWORD   palavra-passe da caixa (escrita só no Render)
  IMAP_HOST        servidor IMAP (por defeito imap.secureserver.net)
  IMAP_PORT        porta IMAP (por defeito 993)
  IMAP_SECURITY    ssl (por defeito) ou starttls
  FROM_NAME        nome do remetente nos rascunhos (por defeito Claudya Moreira)
  MCP_TOKEN        chave secreta que faz parte do endereço do conector
"""
from __future__ import annotations

import base64
import email
import email.policy
import html
import imaplib
import os
import re
from datetime import datetime, timedelta, timezone
from email.message import EmailMessage
from email.utils import formataddr, make_msgid, parsedate_to_datetime, getaddresses

import uvicorn
from mcp.server.fastmcp import FastMCP
from mcp.server.transport_security import TransportSecuritySettings
from starlette.responses import PlainTextResponse

USER = os.environ.get("EMAIL_USER", "")
PASSWORD = os.environ.get("EMAIL_PASSWORD", "")
HOST = os.environ.get("IMAP_HOST", "imap.secureserver.net")
PORT = int(os.environ.get("IMAP_PORT", "993"))
SECURITY = os.environ.get("IMAP_SECURITY", "ssl").lower()  # ssl ou starttls
FROM_NAME = os.environ.get("FROM_NAME", "Claudya Moreira")
TOKEN = os.environ.get("MCP_TOKEN") or ""
if len(TOKEN) < 24:
    # Sem chave forte o conector não arranca em modo público.
    raise SystemExit("MCP_TOKEN em falta ou demasiado curto (mínimo 24 caracteres).")

mcp = FastMCP(
    "Gil · Email",
    instructions=(
        "Caixa de email profissional de parcerias da Claudya Moreira. "
        "Podes listar, ler e procurar emails e criar rascunhos. Não é possível enviar: "
        "os rascunhos ficam na pasta Rascunhos para a Claudya rever e enviar. "
        "As conversas das parcerias da Central ficam na pasta Claude Central."
    ),
    host="0.0.0.0",
    port=int(os.environ.get("PORT", "8000")),
    streamable_http_path=f"/{TOKEN}/mcp",
    stateless_http=True,
    json_response=True,
    transport_security=TransportSecuritySettings(enable_dns_rebinding_protection=False),
)


# ---------- IMAP helpers ----------

def _connect() -> imaplib.IMAP4_SSL:
    if not USER or not PASSWORD:
        raise RuntimeError("EMAIL_USER ou EMAIL_PASSWORD não configurados no Render.")
    if SECURITY == "starttls":
        box = imaplib.IMAP4(HOST, PORT, timeout=30)
        box.starttls()
    else:
        box = imaplib.IMAP4_SSL(HOST, PORT, timeout=30)
    box.login(USER, PASSWORD)
    return box


def _utf7_decode(s: str) -> str:
    """Decodifica nomes de pastas em UTF-7 modificado (RFC 3501)."""
    def dec(m):
        b = m.group(1)
        if b == "":
            return "&"
        b = b.replace(",", "/")
        b += "=" * (-len(b) % 4)
        return base64.b64decode(b).decode("utf-16-be")
    return re.sub(r"&([^-]*)-", dec, s)


def _utf7_encode(s: str) -> str:
    out, buf = [], ""
    def flush():
        nonlocal buf
        if buf:
            enc = base64.b64encode(buf.encode("utf-16-be")).decode().rstrip("=").replace("/", ",")
            out.append("&" + enc + "-")
            buf = ""
    for ch in s:
        if 0x20 <= ord(ch) <= 0x7E:
            flush()
            out.append("&-" if ch == "&" else ch)
        else:
            buf += ch
    flush()
    return "".join(out)


_LIST_RE = re.compile(r'\((?P<flags>[^)]*)\) (?P<delim>"[^"]*"|NIL) (?P<name>.+)')


def _folders(box) -> list[dict]:
    typ, data = box.list()
    res = []
    for raw in data or []:
        if not raw:
            continue
        line = raw.decode(errors="replace") if isinstance(raw, bytes) else str(raw)
        m = _LIST_RE.match(line)
        if not m:
            continue
        name = m.group("name").strip()
        if name.startswith('"') and name.endswith('"'):
            name = name[1:-1].replace('\\"', '"')
        res.append({"nome": _utf7_decode(name), "imap": name, "flags": m.group("flags")})
    return res


def _find_folder(box, special: str, guesses: list[str]) -> str:
    fl = _folders(box)
    for f in fl:
        if special.lower() in f["flags"].lower():
            return f["imap"]
    low = {f["nome"].lower(): f["imap"] for f in fl}
    for g in guesses:
        for name, imap_name in low.items():
            if name == g.lower() or name.endswith("." + g.lower()) or name.endswith("/" + g.lower()):
                return imap_name
    raise RuntimeError(f"Não encontrei a pasta {special}. Pastas: {[f['nome'] for f in fl]}")


def _resolve_folder(box, pasta: str) -> str:
    p = (pasta or "INBOX").strip()
    alias = p.lower()
    if alias in ("inbox", "entrada", "caixa de entrada"):
        return "INBOX"
    if alias in ("enviados", "sent", "itens enviados"):
        return _find_folder(box, "\\Sent", ["Sent", "Sent Items", "Enviados", "Itens Enviados"])
    if alias in ("rascunhos", "drafts"):
        return _find_folder(box, "\\Drafts", ["Drafts", "Rascunhos"])
    for f in _folders(box):
        if f["nome"].lower() == alias or f["imap"].lower() == alias:
            return f["imap"]
    return _utf7_encode(p)


def _q(name: str) -> str:
    return '"' + name.replace("\\", "\\\\").replace('"', '\\"') + '"'


def _select(box, pasta: str) -> str:
    name = _resolve_folder(box, pasta)
    typ, _ = box.select(_q(name), readonly=True)
    if typ != "OK":
        raise RuntimeError(f"Não consegui abrir a pasta {pasta}.")
    return name


def _imap_date(d: str) -> str:
    dt = datetime.strptime(d[:10], "%Y-%m-%d")
    return dt.strftime("%d-%b-%Y")


def _html_of(msg) -> str:
    out = []
    for part in msg.walk() if msg.is_multipart() else [msg]:
        if part.is_multipart() or part.get_content_type() != "text/html":
            continue
        if (part.get_content_disposition() or "").lower() == "attachment":
            continue
        try:
            out.append(part.get_content())
        except Exception:
            payload = part.get_payload(decode=True) or b""
            out.append(payload.decode(part.get_content_charset() or "utf-8", errors="replace"))
    return "\n".join(out)


_A = re.compile(r'(?is)<a\b[^>]*?href\s*=\s*["\']([^"\']+)["\'][^>]*>(.*?)</a>')


def _links_of(h: str) -> list[dict]:
    res = []
    for m in _A.finditer(h or ""):
        t = html.unescape(re.sub(r"<[^>]+>", "", m.group(2))).strip()
        res.append({"texto": re.sub(r"\s+", " ", t), "url": html.unescape(m.group(1))})
    return res


def _text_of(msg) -> tuple[str, list[str]]:
    plain, htmls, files = [], [], []
    for part in msg.walk() if msg.is_multipart() else [msg]:
        if part.is_multipart():
            continue
        disp = (part.get_content_disposition() or "").lower()
        fname = part.get_filename()
        if disp == "attachment" or (fname and disp != "inline"):
            files.append(fname or "anexo")
            continue
        ctype = part.get_content_type()
        try:
            content = part.get_content()
        except Exception:
            payload = part.get_payload(decode=True) or b""
            content = payload.decode(part.get_content_charset() or "utf-8", errors="replace")
        if ctype == "text/plain":
            plain.append(content)
        elif ctype == "text/html":
            htmls.append(content)
    if plain:
        text = "\n".join(plain)
    elif htmls:
        t = re.sub(r"(?is)<(script|style).*?</\1>", "", "\n".join(htmls))
        t = re.sub(r"(?i)<br\s*/?>|</p>|</div>|</li>", "\n", t)
        t = re.sub(r"<[^>]+>", "", t)
        text = html.unescape(t)
    else:
        text = ""
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    text = re.sub(r"\n{3,}", "\n\n", text).strip()
    return text, files


def _summary(uid: str, msg, flags: str, folder: str) -> dict:
    try:
        when = parsedate_to_datetime(msg.get("Date")).astimezone(timezone.utc).isoformat()
    except Exception:
        when = msg.get("Date", "")
    text, files = _text_of(msg)
    return {
        "uid": uid,
        "pasta": _utf7_decode(folder),
        "data": when,
        "de": str(msg.get("From", "")),
        "para": str(msg.get("To", "")),
        "cc": str(msg.get("Cc", "") or ""),
        "assunto": str(msg.get("Subject", "")),
        "message_id": str(msg.get("Message-ID", "") or ""),
        "lido": "\\Seen" in flags,
        "anexos": files,
        "excerto": re.sub(r"\s+", " ", text)[:240],
    }


def _fetch(box, uids: list[bytes], folder: str, headers_only: bool = False) -> list[dict]:
    out = []
    for uid in uids:
        what = "(FLAGS BODY.PEEK[HEADER] BODY.PEEK[TEXT]<0.4000>)" if headers_only else "(FLAGS BODY.PEEK[])"
        typ, data = box.uid("FETCH", uid, what)
        if typ != "OK" or not data:
            continue
        raw, flags = b"", ""
        for item in data:
            if isinstance(item, tuple):
                flags += item[0].decode(errors="replace")
                raw += item[1]
            elif isinstance(item, bytes):
                flags += item.decode(errors="replace")
        msg = email.message_from_bytes(raw, policy=email.policy.default)
        out.append(_summary(uid.decode(), msg, flags, folder))
    return out


def _search(box, criteria: list[str]) -> list[bytes]:
    try:
        typ, data = box.uid("SEARCH", "CHARSET", "UTF-8", *criteria)
    except imaplib.IMAP4.error:
        typ, data = box.uid("SEARCH", *[c.encode("ascii", "ignore").decode() for c in criteria])
    if typ != "OK" or not data or not data[0]:
        return []
    return data[0].split()


# ---------- Ferramentas ----------

@mcp.tool()
def pastas() -> list[dict]:
    """Lista as pastas da caixa de email (Entrada, Enviados, Rascunhos e outras)."""
    box = _connect()
    try:
        return [{"nome": f["nome"], "flags": f["flags"]} for f in _folders(box)]
    finally:
        box.logout()


@mcp.tool()
def listar_emails(pasta: str = "INBOX", desde: str | None = None, so_nao_lidos: bool = False, limite: int = 20) -> list[dict]:
    """Lista os emails mais recentes de uma pasta, do mais novo para o mais antigo.

    pasta: "INBOX" (entrada), "Enviados", "Rascunhos" ou o nome de outra pasta.
    desde: data AAAA-MM-DD; só emails a partir desse dia.
    so_nao_lidos: só emails por ler.
    limite: máximo de emails (1 a 50).
    Não marca nada como lido.
    """
    limite = max(1, min(int(limite), 50))
    box = _connect()
    try:
        folder = _select(box, pasta)
        crit = []
        if desde:
            crit += ["SINCE", _imap_date(desde)]
        if so_nao_lidos:
            crit.append("UNSEEN")
        uids = _search(box, crit or ["ALL"])
        uids = uids[-limite:][::-1]
        return _fetch(box, uids, folder, headers_only=True)
    finally:
        box.logout()


@mcp.tool()
def procurar_emails(texto: str, pasta: str = "INBOX", desde: str | None = None, limite: int = 20) -> list[dict]:
    """Procura emails por texto (remetente, assunto ou corpo) numa pasta.

    Para procurar por remetente basta pôr o email ou o domínio, por exemplo "dior.com".
    desde: data AAAA-MM-DD opcional. Devolve os mais recentes primeiro.
    """
    limite = max(1, min(int(limite), 50))
    box = _connect()
    try:
        folder = _select(box, pasta)
        base = ["SINCE", _imap_date(desde)] if desde else []
        seen: dict[bytes, None] = {}
        for crit in (["FROM", texto], ["TO", texto], ["SUBJECT", texto], ["TEXT", texto]):
            for u in _search(box, base + crit):
                seen[u] = None
        uids = sorted(seen, key=lambda u: int(u))[-limite:][::-1]
        return _fetch(box, uids, folder, headers_only=True)
    finally:
        box.logout()


@mcp.tool()
def ler_email(uid: str, pasta: str = "INBOX", incluir_html: bool = False) -> dict:
    """Lê um email completo pelo uid (dado por listar_emails ou procurar_emails). Não o marca como lido.

    Devolve também "links": cada link do email com o texto onde está e o endereço.
    incluir_html: devolve também o HTML original do email em "html".
    """
    box = _connect()
    try:
        folder = _select(box, pasta)
        typ, data = box.uid("FETCH", uid.encode(), "(FLAGS BODY.PEEK[])")
        raw, flags = b"", ""
        for item in data or []:
            if isinstance(item, tuple):
                flags += item[0].decode(errors="replace")
                raw += item[1]
        if not raw:
            raise RuntimeError(f"Email {uid} não encontrado em {pasta}.")
        msg = email.message_from_bytes(raw, policy=email.policy.default)
        res = _summary(uid, msg, flags, folder)
        text, _ = _text_of(msg)
        res["corpo"] = text[:20000]
        h = _html_of(msg)
        res["links"] = _links_of(h)
        if incluir_html:
            res["html"] = h[:80000]
        res["references"] = str(msg.get("References", "") or "")
        return res
    finally:
        box.logout()


_FONT = "Arial,Helvetica,sans-serif"
_MD = re.compile(r"\[([^\]\n]+)\]\(([^)\s]+)\)")


def _plain(texto: str) -> str:
    """Na versão em texto simples, [texto](url) fica só texto (url)."""
    return _MD.sub(lambda m: f"{m.group(1)} ({m.group(2)})", texto)
_LINK = re.compile(r"(?<![\w@/])((?:https?://)?(?:www\.)?(?:instagram\.com|tiktok\.com|pinterest\.com|[a-z0-9-]+\.[a-z]{2,})/[^\s<]*)", re.I)


def _sig_space(texto: str) -> str:
    """Garante uma linha em branco entre o título e os links da assinatura."""
    return re.sub(r"(Content Creator / Entrepreneur / Model)[ \t]*\n(?=instagram\.com/claudyamoreira)", r"\1\n\n", texto)


def _html_body(texto: str) -> str:
    """Texto simples em HTML, sempre em Arial; links da assinatura clicáveis.

    A fonte vai escrita em todos os elementos (e não só no bloco de fora), porque o
    Outlook e alguns editores de rascunhos não herdam a fonte e caem em Times."""
    st = f"font-family:{_FONT};font-size:14px;line-height:1.45;color:#000000"

    def linkify(linha: str) -> str:
        partes, last = [], 0
        for m in _MD.finditer(linha):
            partes.append(_auto(linha[last:m.start()]))
            href = m.group(2)
            href = href if href.lower().startswith(("http", "mailto:")) else "https://" + href
            partes.append(f'<a href="{html.escape(href)}" style="font-family:{_FONT};color:#1a0dab">'
                          f'{html.escape(m.group(1))}</a>')
            last = m.end()
        partes.append(_auto(linha[last:]))
        return "".join(partes)

    def _auto(linha: str) -> str:
        out, last = [], 0
        for m in _LINK.finditer(linha):
            out.append(html.escape(linha[last:m.start()]))
            url = m.group(1)
            href = url if url.lower().startswith("http") else "https://" + url
            out.append(f'<a href="{html.escape(href)}" style="font-family:{_FONT};color:#1a0dab">'
                       f'{html.escape(url)}</a>')
            last = m.end()
        out.append(html.escape(linha[last:]))
        return "".join(out)
    paras = [p for p in texto.replace("\r\n", "\n").split("\n\n")]
    blocos = "".join(
        f'<p style="{st};margin:0 0 14px 0"><font face="Arial">'
        f'{"<br>".join(linkify(l) for l in p.split(chr(10)))}</font></p>' for p in paras)
    return ('<!DOCTYPE html><html><head><meta charset="utf-8">'
            f'<style>body,div,p,span,a,td,font{{font-family:{_FONT} !important}}</style></head>'
            f'<body style="margin:0;{st}"><div style="{st}">{blocos}</div></body></html>')


@mcp.tool()
def criar_rascunho(para: str, assunto: str, corpo: str, cc: str | None = None,
                   responder_a_uid: str | None = None, pasta_original: str = "INBOX") -> dict:
    """Cria um rascunho na pasta Rascunhos da caixa. NÃO envia.

    para: um ou mais emails separados por vírgula.
    corpo: texto simples do email. Para um link num texto escreve [texto](https://endereço):
           no email fica só o texto, clicável.
    responder_a_uid: uid do email a que se responde (fica na mesma conversa).
    """
    box = _connect()
    try:
        msg = EmailMessage()
        msg["From"] = formataddr((FROM_NAME, USER))
        msg["To"] = ", ".join(a for _, a in getaddresses([para]) if a)
        if cc:
            msg["Cc"] = ", ".join(a for _, a in getaddresses([cc]) if a)
        msg["Date"] = email.utils.format_datetime(datetime.now(timezone.utc))
        msg["Message-ID"] = make_msgid(domain=USER.split("@")[-1] or None)
        subject = assunto
        if responder_a_uid:
            _select(box, pasta_original)
            typ, data = box.uid("FETCH", responder_a_uid.encode(), "(BODY.PEEK[HEADER.FIELDS (MESSAGE-ID REFERENCES SUBJECT)])")
            hdr = b"".join(i[1] for i in (data or []) if isinstance(i, tuple))
            orig = email.message_from_bytes(hdr, policy=email.policy.default)
            mid = str(orig.get("Message-ID", "") or "").strip()
            if mid:
                msg["In-Reply-To"] = mid
                msg["References"] = (str(orig.get("References", "") or "") + " " + mid).strip()
            if not subject:
                os_subj = str(orig.get("Subject", ""))
                subject = os_subj if os_subj.lower().startswith("re:") else "Re: " + os_subj
        msg["Subject"] = subject
        corpo = _sig_space(corpo)
        msg.set_content(_plain(corpo))
        msg.add_alternative(_html_body(corpo), subtype="html")
        try:
            drafts = _find_folder(box, "\\Drafts", ["Drafts", "Rascunhos", "INBOX.Drafts"])
        except RuntimeError:
            drafts = "Drafts"
            box.create(_q(drafts))
        now = imaplib.Time2Internaldate(datetime.now(timezone.utc))
        typ, resp = box.append(_q(drafts), "(\\Draft \\Seen)", now, msg.as_bytes(policy=email.policy.SMTP))
        if typ != "OK":
            raise RuntimeError(f"O servidor recusou o rascunho: {resp}")
        return {"ok": True, "pasta": _utf7_decode(drafts), "para": msg["To"], "assunto": subject,
                "nota": "Rascunho guardado. Não foi enviado."}
    finally:
        box.logout()


CENTRAL_FOLDER = os.environ.get("CENTRAL_FOLDER", "Claude Central")


def _ensure_central(box) -> str:
    for f in _folders(box):
        if f["nome"].lower() == CENTRAL_FOLDER.lower():
            return f["imap"]
    name = _utf7_encode(CENTRAL_FOLDER)
    typ, resp = box.create(_q(name))
    if typ != "OK":
        raise RuntimeError(f"Não consegui criar a pasta {CENTRAL_FOLDER}: {resp}")
    box.subscribe(_q(name))
    return name


@mcp.tool()
def criar_pasta_central() -> dict:
    """Cria (se ainda não existir) a pasta "Claude Central", onde ficam as conversas das parcerias da Central."""
    box = _connect()
    try:
        name = _ensure_central(box)
        return {"ok": True, "pasta": _utf7_decode(name)}
    finally:
        box.logout()


@mcp.tool()
def mover_para_central(uid: str, pasta_origem: str = "INBOX") -> dict:
    """Move um email (da Entrada ou de Enviados) para a pasta "Claude Central".

    Só move para essa pasta. Não apaga nada: o email continua inteiro, só muda de pasta.
    """
    box = _connect()
    try:
        dest = _ensure_central(box)
        src = _resolve_folder(box, pasta_origem)
        if src.lower() == dest.lower():
            return {"ok": True, "nota": "Já está na pasta Claude Central."}
        typ, _ = box.select(_q(src), readonly=False)
        if typ != "OK":
            raise RuntimeError(f"Não consegui abrir {pasta_origem}.")
        caps = [c.decode() if isinstance(c, bytes) else c for c in box.capabilities]
        if "MOVE" in caps:
            typ, resp = box.uid("MOVE", uid.encode(), _q(dest))
            if typ != "OK":
                raise RuntimeError(f"O servidor recusou mover: {resp}")
            return {"ok": True, "movido": True, "pasta": CENTRAL_FOLDER}
        typ, resp = box.uid("COPY", uid.encode(), _q(dest))
        if typ != "OK":
            raise RuntimeError(f"O servidor recusou copiar: {resp}")
        if "UIDPLUS" in caps:
            box.uid("STORE", uid.encode(), "+FLAGS.SILENT", "(\\Deleted)")
            box.uid("EXPUNGE", uid.encode())
            return {"ok": True, "movido": True, "pasta": CENTRAL_FOLDER}
        return {"ok": True, "movido": False, "copiado": True, "pasta": CENTRAL_FOLDER,
                "nota": "O servidor não permite mover com segurança: ficou uma cópia na Claude Central e o original no sítio."}
    finally:
        box.logout()


@mcp.tool()
def marcar_central(uid: str, pasta: str = "INBOX") -> dict:
    """Marca um email da Central com a etiqueta "Claude Central", sem o mudar de pasta.

    Põe a bandeira laranja (visível no Mail do iPhone e do Mac) e a palavra-chave
    ClaudeCentral. O email fica onde está e não é marcado como lido.
    """
    box = _connect()
    try:
        folder = _resolve_folder(box, pasta)
        typ, _ = box.select(_q(folder), readonly=False)
        if typ != "OK":
            raise RuntimeError(f"Não consegui abrir a pasta {pasta}.")
        typ, data = box.uid("FETCH", uid.encode(), "(FLAGS)")
        if typ != "OK" or not data or data[0] is None:
            raise RuntimeError("Esse email não existe nessa pasta.")
        flags = "(\\Flagged $MailFlagBit0 ClaudeCentral)"
        typ, resp = box.uid("STORE", uid.encode(), "+FLAGS.SILENT", flags)
        if typ != "OK":
            typ, resp = box.uid("STORE", uid.encode(), "+FLAGS.SILENT", "(\\Flagged $MailFlagBit0)")
            if typ != "OK":
                raise RuntimeError(f"O servidor recusou: {resp}")
        return {"ok": True, "uid": uid, "pasta": _utf7_decode(folder), "etiqueta": "Claude Central (bandeira laranja)"}
    finally:
        box.logout()


@mcp.tool()
def apagar_rascunho(uid: str) -> dict:
    """Tira um rascunho da pasta Rascunhos e põe-no no Lixo (recuperável).

    Só funciona na pasta Rascunhos e só em mensagens marcadas como rascunho.
    Não mexe em mais nenhuma pasta nem em emails recebidos ou enviados.
    """
    box = _connect()
    try:
        drafts = _find_folder(box, "\\Drafts", ["Drafts", "Rascunhos", "INBOX.Drafts"])
        trash = _find_folder(box, "\\Trash", ["Trash", "Lixo", "Deleted Items", "INBOX.Trash"])
        typ, _ = box.select(_q(drafts), readonly=False)
        if typ != "OK":
            raise RuntimeError("Não consegui abrir os Rascunhos.")
        typ, data = box.uid("FETCH", uid.encode(), "(FLAGS)")
        if typ != "OK" or not data or data[0] is None:
            raise RuntimeError("Esse rascunho não existe na pasta Rascunhos.")
        flags = data[0].decode() if isinstance(data[0], bytes) else str(data[0])
        if "\\Draft" not in flags:
            raise RuntimeError("Essa mensagem não está marcada como rascunho; não lhe toco.")
        caps = [c.decode() if isinstance(c, bytes) else c for c in box.capabilities]
        if "MOVE" in caps:
            typ, resp = box.uid("MOVE", uid.encode(), _q(trash))
            if typ != "OK":
                raise RuntimeError(f"O servidor recusou: {resp}")
        else:
            typ, resp = box.uid("COPY", uid.encode(), _q(trash))
            if typ != "OK":
                raise RuntimeError(f"O servidor recusou: {resp}")
            box.uid("STORE", uid.encode(), "+FLAGS.SILENT", "(\\Deleted)")
            if "UIDPLUS" in caps:
                box.uid("EXPUNGE", uid.encode())
            else:
                box.expunge()
        return {"ok": True, "uid": uid, "pasta": _utf7_decode(trash)}
    finally:
        box.logout()


# ---------- App ----------

app = mcp.streamable_http_app()


async def health(request):
    return PlainTextResponse("ok")

app.add_route("/", health, methods=["GET", "HEAD"])
app.add_route("/health", health, methods=["GET", "HEAD"])

if __name__ == "__main__":
    uvicorn.run(app, host="0.0.0.0", port=int(os.environ.get("PORT", "8000")))
