#!/usr/bin/env python3
"""
confluence2sharepoint.py - Migriert einen ganzen Confluence-Bereich (Space) oder
einen Seitenbaum nach SharePoint Online.

Ablauf:
  1. Per Confluence-REST-API werden gelesen: entweder alle Seiten und Blogbeitraege
     eines Bereichs (--space) oder der Unterseitenbaum ab einer Einstiegsseite
     (--entry). Ein manueller HTML-Export ist NICHT noetig. Hat der Bereich mehrere
     oberste Seiten oder Blogbeitraege, entsteht zusaetzlich eine Uebersichtsseite.
  2. Jede Seite wird lokal gesichert (Original-HTML, Anhaenge, offline lesbare
     index.html) im Ordner --out.
  3. Anhaenge/Bilder werden in eine SharePoint-Dokumentbibliothek hochgeladen.
  4. Jede Seite wird als moderne SharePoint-Seite (Websiteseiten / SitePages)
     angelegt und veroeffentlicht. Links zwischen den Seiten und auf Anhaenge
     werden auf die neuen SharePoint-Adressen umgeschrieben.

Geheimnisse kommen aus Umgebungsvariablen:
  CONFLUENCE_TOKEN      Cloud: API-Token  |  Server/Data Center: Personal Access Token
  GRAPH_CLIENT_SECRET   optional; ohne Secret erfolgt eine interaktive Anmeldung (Device Code)

Abhaengigkeiten:  pip install requests beautifulsoup4 msal
"""
import argparse
import csv
import json
import os
import re
import sys
import time
import unicodedata
from html import escape
from pathlib import Path
from urllib.parse import parse_qs, quote, unquote, urljoin, urlparse

import requests
from bs4 import BeautifulSoup

# --------------------------------------------------------------------------- #
# Hilfsfunktionen
# --------------------------------------------------------------------------- #
UMLAUTS = str.maketrans({"ä": "ae", "ö": "oe", "ü": "ue", "Ä": "Ae", "Ö": "Oe", "Ü": "Ue", "ß": "ss"})


def slugify(text, max_len=60):
    text = unicodedata.normalize("NFKD", text.translate(UMLAUTS)).encode("ascii", "ignore").decode()
    text = re.sub(r"[^A-Za-z0-9]+", "-", text).strip("-")
    return text[:max_len].rstrip("-") or "seite"


def safe_filename(name):
    """Zeichen entfernen, die SharePoint/OneDrive in Dateinamen nicht erlaubt."""
    name = re.sub(r'[\\/:*?"<>|#%]', "_", name).strip(" .")
    return name or "datei"


def http(session, method, url, **kw):
    """HTTP-Aufruf mit Wiederholung bei Drosselung (429) und Serverfehlern."""
    kw.setdefault("timeout", 120)
    for attempt in range(6):
        r = session.request(method, url, **kw)
        if r.status_code in (429, 500, 502, 503, 504):
            try:
                wait = int(r.headers.get("Retry-After", 2 ** attempt))
            except ValueError:
                wait = 2 ** attempt
            print(f"    ... HTTP {r.status_code}, neuer Versuch in {wait}s", file=sys.stderr)
            time.sleep(wait)
            continue
        if not r.ok:
            raise RuntimeError(f"{method} {url} -> HTTP {r.status_code}: {r.text[:500]}")
        return r
    raise RuntimeError(f"{method} {url}: zu viele fehlgeschlagene Versuche")


# --------------------------------------------------------------------------- #
# Confluence (Cloud und Server/Data Center, REST API v1)
# --------------------------------------------------------------------------- #
class Confluence:
    def __init__(self, base_url, user, token, body_format):
        self.base = base_url.rstrip("/")
        self.host = urlparse(self.base).netloc
        self.body_format = body_format
        self.s = requests.Session()
        self.s.headers["Accept"] = "application/json"
        if user:  # Cloud: E-Mail + API-Token (Basic Auth)
            self.s.auth = (user, token)
        else:     # Server/Data Center: Personal Access Token
            self.s.headers["Authorization"] = f"Bearer {token}"

    def url(self, path):
        return path if path.startswith("http") else self.base + path

    def get_json(self, path, **params):
        return http(self.s, "GET", self.url(path), params=params or None).json()

    def paged(self, path, **params):
        params.setdefault("limit", 50)
        url = path
        while url:
            data = self.get_json(url, **params)
            yield from data.get("results", [])
            url, params = data.get("_links", {}).get("next"), {}

    def resolve_page_id(self, ref):
        ref = ref.strip()
        if ref.isdigit():
            return ref
        m = re.search(r"/pages/(\d+)", ref) or re.search(r"[?&]pageId=(\d+)", ref)
        if m:
            return m.group(1)
        m = re.search(r"/display/([^/]+)/([^/?#]+)", ref)
        if m:
            key, title = m.group(1), unquote(m.group(2).replace("+", " "))
            res = self.get_json("/rest/api/content", spaceKey=key, title=title, type="page")["results"]
            if res:
                return res[0]["id"]
        sys.exit(f"Konnte keine Seiten-ID aus '{ref}' ermitteln. Bitte die numerische Seiten-ID angeben "
                 "(Confluence: ... -> Seiteninformationen, die ID steht in der URL).")

    def page(self, pid):
        return self.get_json(f"/rest/api/content/{pid}", expand=f"body.{self.body_format},version,space")

    def children(self, pid):
        return list(self.paged(f"/rest/api/content/{pid}/child/page"))

    def attachments(self, pid):
        return list(self.paged(f"/rest/api/content/{pid}/child/attachment"))

    # --- ganzer Bereich (Space) ---
    def space_key(self, ref):
        """Space-Schluessel aus Schluessel, Space-URL, Seiten-URL oder Seiten-ID ermitteln."""
        ref = ref.strip()
        for pat in (r"[?&](?:spaceKey|key)=([^&#]+)", r"/spaces/([^/?#]+)", r"/display/([^/?#]+)"):
            m = re.search(pat, ref)
            if m and m.group(1) != "viewspace.action":
                return unquote(m.group(1))
        if ref.isdigit():  # Seiten-ID -> Bereich dieser Seite
            return self.get_json(f"/rest/api/content/{ref}", expand="space")["space"]["key"]
        if re.fullmatch(r"~?[A-Za-z0-9_.-]+", ref):
            return ref
        sys.exit(f"Konnte keinen Space-Schluessel aus '{ref}' ermitteln. Bitte den Schluessel angeben, z.B. TEAM.")

    def space(self, key):
        return self.get_json(f"/rest/api/space/{quote(key)}", expand="homepage,description.plain")

    def space_content(self, key, kind, root_only=False):
        """Seiten ('page') oder Blogbeitraege ('blogpost') eines Bereichs, optional nur oberste Ebene."""
        params = {"depth": "root"} if root_only else {}
        try:
            return list(self.paged(f"/rest/api/space/{quote(key)}/content/{kind}", **params))
        except RuntimeError as e:
            if not self.host.endswith(".atlassian.net"):
                raise
            # Confluence Cloud: Ausweichen auf REST API v2, falls der v1-Endpunkt abgeschaltet ist
            print(f"     Hinweis: v1-Endpunkt nicht verfuegbar ({str(e)[:80]}), nutze API v2", file=sys.stderr)
            space_id = self.get_json("/api/v2/spaces", keys=key)["results"][0]["id"]
            path = f"/api/v2/spaces/{space_id}/{'pages' if kind == 'page' else 'blogposts'}"
            return list(self._paged_v2(path, **({"depth": "root"} if root_only else {})))

    def _paged_v2(self, path, **params):
        params.setdefault("limit", 100)
        u = urlparse(self.base)
        url = self.base + path
        while url:
            data = http(self.s, "GET", url, params=params or None).json()
            yield from data.get("results", [])
            nxt = data.get("_links", {}).get("next")
            # v2 liefert 'next' relativ zur Domain (/wiki/api/v2/...)
            url = (f"{u.scheme}://{u.netloc}{nxt}" if nxt.startswith("/wiki/") else self.base + nxt) if nxt else None
            params = {}

    def download(self, att, target: Path):
        r = http(self.s, "GET", self.url(att["_links"]["download"]), stream=True)
        with open(target, "wb") as f:
            for chunk in r.iter_content(1 << 20):
                f.write(chunk)


# --------------------------------------------------------------------------- #
# Microsoft Graph / SharePoint Online
# --------------------------------------------------------------------------- #
class Graph:
    API = "https://graph.microsoft.com/v1.0"

    def __init__(self, tenant, client_id, secret=None):
        import msal
        authority = f"https://login.microsoftonline.com/{tenant}"
        self.secret = secret
        if secret:   # App-Anmeldung (Anwendungsberechtigung)
            self.app = msal.ConfidentialClientApplication(client_id, authority=authority, client_credential=secret)
            self.scopes = ["https://graph.microsoft.com/.default"]
        else:        # Interaktive Anmeldung als Benutzer (delegierte Berechtigung)
            self.app = msal.PublicClientApplication(client_id, authority=authority)
            self.scopes = ["Sites.ReadWrite.All"]
        self.s = requests.Session()

    def token(self):
        if self.secret:
            res = self.app.acquire_token_for_client(scopes=self.scopes)
        else:
            accounts = self.app.get_accounts()
            res = self.app.acquire_token_silent(self.scopes, account=accounts[0]) if accounts else None
            if not res:
                flow = self.app.initiate_device_flow(scopes=self.scopes)
                if "user_code" not in flow:
                    sys.exit(f"Device-Code-Anmeldung fehlgeschlagen: {flow}")
                print("\n" + flow["message"] + "\n")
                res = self.app.acquire_token_by_device_flow(flow)
        if "access_token" not in res:
            sys.exit(f"Anmeldung an Microsoft Graph fehlgeschlagen: {res.get('error_description', res)}")
        return res["access_token"]

    def call(self, method, path, **kw):
        headers = kw.pop("headers", {})
        headers["Authorization"] = "Bearer " + self.token()
        url = path if path.startswith("http") else self.API + path
        return http(self.s, method, url, headers=headers, **kw)


class SharePoint:
    def __init__(self, graph, site_url, library, folder):
        self.g = graph
        u = urlparse(site_url.rstrip("/"))
        self.site_url = f"{u.scheme}://{u.netloc}{u.path}"
        site = graph.call("GET", f"/sites/{u.netloc}:{u.path}" if u.path else f"/sites/{u.netloc}").json()
        self.site_id = site["id"]
        if library:
            drives = graph.call("GET", f"/sites/{self.site_id}/drives").json()["value"]
            match = [d for d in drives
                     if d["name"] == library or unquote(d["webUrl"]).rstrip("/").endswith("/" + library)]
            if not match:
                sys.exit(f"Bibliothek '{library}' nicht gefunden. Vorhanden: {', '.join(d['name'] for d in drives)}")
            self.drive_id = match[0]["id"]
        else:
            self.drive_id = graph.call("GET", f"/sites/{self.site_id}/drive").json()["id"]
        self.folder = folder.strip("/")

    def upload(self, local: Path, rel_path):
        path = quote(f"{self.folder}/{rel_path}")
        size = local.stat().st_size
        if size <= 4 * 1024 * 1024:
            r = self.g.call("PUT", f"/drives/{self.drive_id}/root:/{path}:/content"
                                   "?@microsoft.graph.conflictBehavior=replace",
                            data=local.read_bytes(), headers={"Content-Type": "application/octet-stream"})
            return r.json()["webUrl"]
        # Grosse Dateien: Upload-Session in 10-MiB-Stuecken (Vielfaches von 320 KiB)
        sess = self.g.call("POST", f"/drives/{self.drive_id}/root:/{path}:/createUploadSession",
                           json={"item": {"@microsoft.graph.conflictBehavior": "replace"}}).json()
        chunk, pos, r = 32 * 320 * 1024, 0, None
        with open(local, "rb") as f:
            while pos < size:
                data = f.read(chunk)
                end = pos + len(data) - 1
                r = http(self.g.s, "PUT", sess["uploadUrl"], data=data,
                         headers={"Content-Range": f"bytes {pos}-{end}/{size}"})
                pos = end + 1
        return r.json()["webUrl"]

    def page_url(self, name):
        return f"{self.site_url}/SitePages/{name}"

    def create_page(self, name, title, html, publish=True):
        body = {
            "@odata.type": "#microsoft.graph.sitePage",
            "name": name,
            "title": title,
            "pageLayout": "article",
            "showComments": False,
            "showRecommendedPages": False,
            "canvasLayout": {"horizontalSections": [{
                "layout": "oneColumn", "id": "1", "emphasis": "none",
                "columns": [{"id": "1", "width": 12, "webparts": [
                    {"@odata.type": "#microsoft.graph.textWebPart", "innerHtml": html}]}],
            }]},
        }
        page = self.g.call("POST", f"/sites/{self.site_id}/pages", json=body).json()
        if publish:
            self.g.call("POST", f"/sites/{self.site_id}/pages/{page['id']}/microsoft.graph.sitePage/publish")
        return page["id"]

    def delete_page(self, page_id):
        self.g.call("DELETE", f"/sites/{self.site_id}/pages/{page_id}")


# --------------------------------------------------------------------------- #
# HTML-Umwandlung: Confluence-HTML -> HTML, das der SharePoint-Textwebpart kann
# --------------------------------------------------------------------------- #
ALLOWED_TAGS = {"p", "h2", "h3", "h4", "ul", "ol", "li", "table", "thead", "tbody", "tr", "td", "th",
                "a", "strong", "b", "em", "i", "u", "s", "strike", "sub", "sup", "pre", "code",
                "blockquote", "br", "hr", "img"}
ALLOWED_ATTRS = {"a": {"href"}, "td": {"colspan", "rowspan"}, "th": {"colspan", "rowspan"}, "img": {"src", "alt"}}
DROP_TAGS = ["script", "style", "noscript", "iframe", "object", "embed", "svg", "button", "form", "input"]
BLOCK_TAGS = ["p", "div", "section", "article", "h1", "h2", "h3", "h4", "h5", "h6",
              "ul", "ol", "table", "pre", "blockquote"]
BODY_FORMATS = ["export_view", "view", "storage"]
ATT_RE = re.compile(r"/download/(?:attachments|thumbnails)/(\d+)/([^/?#]+)")
PAGE_RE = re.compile(r"/pages/(\d+)")
DISPLAY_RE = re.compile(r"/display/[^/]+/([^/?#]+)")
SPACE_HOME_RE = re.compile(r"/(?:spaces|display)/([^/?#]+)/?(?:overview)?$")


class Converter:
    def __init__(self, conf, id2url, title2url, att2url, keep_images=False):
        self.base, self.host = conf.base, conf.host
        self.id2url, self.title2url, self.att2url = id2url, title2url, att2url
        self.keep_images = keep_images  # True nur fuer den lokalen Offline-Export
        self.space_home = {}            # Space-Schluessel -> URL der Startseite (fuer Links auf den Bereich)

    def target_for(self, href):
        if href.startswith("#"):
            return href
        absu = urljoin(self.base + "/", href)
        u = urlparse(absu)
        if u.netloc != self.host:
            return absu
        m = ATT_RE.search(u.path)
        if m:
            return self.att2url.get((m.group(1), unquote(m.group(2))), absu)
        m = PAGE_RE.search(u.path)
        pid = m.group(1) if m else parse_qs(u.query).get("pageId", [None])[0]
        if pid and pid in self.id2url:
            return self.id2url[pid]
        m = DISPLAY_RE.search(u.path)
        if m:
            title = unquote(m.group(1).replace("+", " "))
            if title in self.title2url:
                return self.title2url[title]
        m = SPACE_HOME_RE.search(u.path)
        if m and unquote(m.group(1)) in self.space_home:
            return self.space_home[unquote(m.group(1))]
        return absu  # Seite liegt ausserhalb des migrierten Baums -> bleibt Link nach Confluence

    def convert(self, html):
        soup = BeautifulSoup(html, "html.parser")
        for t in soup.find_all(DROP_TAGS):
            t.decompose()

        # Bilder: Der SharePoint-Textwebpart kann keine Bilder -> Link auf die hochgeladene Datei
        for img in soup.find_all("img"):
            classes = img.get("class") or []
            if "emoticon" in classes:
                img.replace_with(img.get("alt") or "")
                continue
            src = img.get("data-image-src") or img.get("src") or ""
            if not src or src.startswith("data:"):
                img.decompose()
                continue
            target = self.target_for(src)
            if self.keep_images:
                img.attrs = {"src": target, "alt": img.get("alt", "")}
                continue
            name = (img.get("data-linked-resource-default-alias")
                    or unquote(urlparse(src).path.rsplit("/", 1)[-1]) or "Bild")
            label = f"[Bild: {name}]"
            if img.find_parent("a"):
                img.replace_with(label)
            else:
                a = soup.new_tag("a", href=target)
                a.string = label
                img.replace_with(a)

        # Ueberschriften: h1->h2, h2->h3, h3->h4 (Textwebpart kennt nur h2-h4)
        for h in soup.find_all(re.compile(r"^h[1-6]$")):
            n = int(h.name[1])
            if n <= 3:
                h.name = f"h{n + 1}"
            else:
                h.name = "p"
                strong = soup.new_tag("strong")
                for child in list(h.contents):
                    strong.append(child.extract())
                h.append(strong)

        # Container ohne Blockinhalt werden Absaetze, sonst aufgeloest (innerste zuerst)
        for div in reversed(soup.find_all(["div", "section", "article"])):
            if div.find(BLOCK_TAGS):
                div.unwrap()
            else:
                div.name = "p"
                div.attrs = {}

        # Nicht unterstuetzte Tags aufloesen, Attribute bereinigen, Links umschreiben
        for tag in soup.find_all(True):
            if tag.name not in ALLOWED_TAGS:
                tag.unwrap()
                continue
            keep = ALLOWED_ATTRS.get(tag.name, set())
            tag.attrs = {k: v for k, v in tag.attrs.items() if k in keep}
            if tag.name == "a" and tag.get("href"):
                tag["href"] = self.target_for(tag["href"])
        return str(soup)


def frame(node, body, byid, id2url, att_links):
    """Kopf (uebergeordnete Seite) und Fuss (Unterseiten, Anhaenge, Originallink) ergaenzen."""
    parts = []
    parent = byid.get(node["parent"])
    if parent:
        parts.append(f'<p><em>Übergeordnete Seite: <a href="{escape(id2url[parent["id"]])}">'
                     f'{escape(parent["title"])}</a></em></p>')
    parts.append(body)
    kids = [byid[c] for c in node["children"] if c in byid]
    if kids:
        parts.append("<h2>Unterseiten</h2><ul>" + "".join(
            f'<li><a href="{escape(id2url[k["id"]])}">{escape(k["title"])}</a></li>' for k in kids) + "</ul>")
    blogs = [byid[c] for c in node.get("blogs", []) if c in byid]
    if blogs:
        parts.append("<h2>Blogbeiträge</h2><ul>" + "".join(
            f'<li><a href="{escape(id2url[k["id"]])}">{escape(k["title"])}</a></li>' for k in blogs) + "</ul>")
    if att_links:
        parts.append("<h2>Anhänge</h2><ul>" + "".join(
            f'<li><a href="{escape(url)}">{escape(name)}</a></li>' for name, url in att_links) + "</ul>")
    parts.append(f'<p><em>Migriert aus Confluence: <a href="{escape(node["webui"])}">Originalseite</a></em></p>')
    return "\n".join(parts)


# --------------------------------------------------------------------------- #
# Hauptprogramm
# --------------------------------------------------------------------------- #
def build_parser():
    ap = argparse.ArgumentParser(
        description="Confluence-Seitenbaum nach SharePoint Online migrieren. "
                    "Ohne Argumente (oder mit --gui) startet die Eingabemaske.")
    scope = ap.add_mutually_exclusive_group(required=True)
    scope.add_argument("--space", help="Ganzen Bereich migrieren: Space-Schluessel (z.B. TEAM) oder eine URL "
                                       "aus dem Bereich")
    scope.add_argument("--entry", help="Nur einen Seitenbaum migrieren: URL oder Seiten-ID der Einstiegsseite")
    ap.add_argument("--confluence-url", required=True,
                    help="Basis-URL, z.B. https://firma.atlassian.net/wiki oder https://confluence.firma.de")
    ap.add_argument("--confluence-user", help="Nur Confluence Cloud: Ihre E-Mail-Adresse")
    ap.add_argument("--body-format", default="export_view", choices=BODY_FORMATS,
                    help="Welche Darstellung von Confluence geholt wird (Standard: export_view)")
    ap.add_argument("--max-depth", type=int, default=-1,
                    help="Ebenen unter der Einstiegsseite bzw. unter jeder obersten Seite des Bereichs "
                         "(0 = nur diese Seite(n), -1 = alle)")
    ap.add_argument("--no-blogposts", dest="include_blogposts", action="store_false",
                    help="Bei --space die Blogbeitraege nicht mitnehmen")
    ap.add_argument("--out", default="export", help="Lokaler Ordner fuer Sicherung und Statusdatei")
    ap.add_argument("--export-only", action="store_true", help="Nur lokal sichern, nichts nach SharePoint")
    ap.add_argument("--sharepoint-site", help="z.B. https://firma.sharepoint.com/sites/Wiki")
    ap.add_argument("--library", help="Dokumentbibliothek fuer Anhaenge (Standard: 'Dokumente' der Site)")
    ap.add_argument("--folder", default="Confluence-Anhaenge", help="Ordner in der Bibliothek")
    ap.add_argument("--tenant", help="Entra-ID-Mandant, z.B. firma.onmicrosoft.com oder Tenant-ID")
    ap.add_argument("--client-id", help="Anwendungs-ID (Client-ID) der App-Registrierung")
    ap.add_argument("--draft", action="store_true", help="Seiten nur als Entwurf anlegen, nicht veroeffentlichen")
    ap.add_argument("--force", action="store_true", help="Bereits migrierte Seiten loeschen und neu anlegen")
    return ap


def main():
    if len(sys.argv) == 1 or "--gui" in sys.argv:
        gui()
        return
    args = build_parser().parse_args()
    args.confluence_token = os.environ.get("CONFLUENCE_TOKEN")
    args.graph_secret = os.environ.get("GRAPH_CLIENT_SECRET")
    run(args)


def run(args):
    """Fuehrt die Migration aus. Wird von der Kommandozeile und der Eingabemaske benutzt."""
    token = args.confluence_token
    if not token:
        sys.exit("Bitte die Umgebungsvariable CONFLUENCE_TOKEN setzen (bzw. das Token in der Maske eintragen).")
    if not args.export_only and not (args.sharepoint_site and args.tenant and args.client_id):
        sys.exit("Fuer die Migration werden --sharepoint-site, --tenant und --client-id benoetigt "
                 "(oder --export-only fuer einen reinen Testlauf).")

    conf = Confluence(args.confluence_url, args.confluence_user, token, args.body_format)
    out = Path(args.out)
    out.mkdir(parents=True, exist_ok=True)

    # 1. Seiten lesen -----------------------------------------------------
    print("1/4  Lese Seiten aus Confluence ...")
    nodes, seen, errors = [], set(), []

    def add_node(pid, parent, depth, kind="page"):
        page = conf.page(pid)
        node = {"id": pid, "title": page["title"], "parent": parent, "depth": depth, "kind": kind,
                "html": page["body"][args.body_format]["value"],
                "webui": conf.url(page["_links"]["webui"]), "children": []}
        node["slug"] = f"{slugify(node['title'])}-{pid}"
        node["name"] = node["slug"] + ".aspx"
        nodes.append(node)
        print("     " + "  " * depth + ("- [Blog] " if kind == "blog" else "- ") + node["title"])
        return node

    def walk(pid, parent, depth):
        if pid in seen:
            return
        seen.add(pid)
        try:
            node = add_node(pid, parent, depth)
        except RuntimeError as e:  # z.B. eingeschraenkte Seite: protokollieren und weitermachen
            errors.append(f"Seite {pid} nicht lesbar: {e}")
            print(f"     FEHLER Seite {pid}: {e}", file=sys.stderr)
            return
        if args.max_depth < 0 or depth < args.max_depth:
            for child in conf.children(pid):
                node["children"].append(child["id"])
                walk(child["id"], pid, depth + 1)

    space_home = {}
    if getattr(args, "space", None):
        key = conf.space_key(args.space)
        space = conf.space(key)
        roots = [p["id"] for p in conf.space_content(key, "page", root_only=True)]
        home = str((space.get("homepage") or {}).get("id", ""))
        if home in roots:  # Startseite des Bereichs zuerst
            roots.remove(home)
            roots.insert(0, home)
        blogs = ([b["id"] for b in conf.space_content(key, "blogpost")]
                 if getattr(args, "include_blogposts", True) else [])
        print(f"     Bereich '{space['name']}' ({key}): {len(roots)} Seite(n) auf oberster Ebene, "
              f"{len(blogs)} Blogbeitrag/-beitraege")
        if not roots and not blogs:
            sys.exit(f"Im Bereich {key} wurden keine Seiten gefunden (Berechtigungen pruefen).")
        overview = None
        if len(roots) > 1 or blogs:
            # Mehrere oberste Seiten oder Blogs: eine Uebersichtsseite fuer den Bereich erzeugen
            desc = ((space.get("description") or {}).get("plain") or {}).get("value", "")
            overview = {"id": f"space-{key}", "title": space["name"], "parent": None, "depth": 0,
                        "kind": "overview", "synthetic": True, "children": roots, "blogs": blogs,
                        "html": (f"<p>{escape(desc)}</p>" if desc else "")
                                + f"<p>Übersicht des Confluence-Bereichs {escape(space['name'])} ({escape(key)}).</p>",
                        "webui": conf.url(space["_links"]["webui"])}
            overview["slug"] = f"{slugify(space['name'])}-{slugify(key)}-uebersicht"
            overview["name"] = overview["slug"] + ".aspx"
            nodes.append(overview)
            print(f"     [Uebersicht] {space['name']}")
        for r in roots:
            walk(r, overview["id"] if overview else None, 0)
        for b in blogs:
            if b not in seen:
                seen.add(b)
                try:
                    add_node(b, overview["id"], 0, kind="blog")
                except RuntimeError as e:
                    errors.append(f"Blogbeitrag {b} nicht lesbar: {e}")
                    print(f"     FEHLER Blogbeitrag {b}: {e}", file=sys.stderr)
        if overview:  # nicht lesbare Seiten aus der Uebersicht entfernen
            overview["children"] = [r for r in roots if any(n["id"] == r for n in nodes)]
        space_home[key] = nodes[0]["id"] if nodes else None
    else:
        walk(conf.resolve_page_id(args.entry), None, 0)
    if not nodes:
        sys.exit("Keine Seite konnte gelesen werden.")
    byid = {n["id"]: n for n in nodes}
    root_id = nodes[0]["id"]
    print(f"     {len(nodes)} Seite(n) gefunden.")

    # 2. Lokal sichern ------------------------------------------------------
    print("2/4  Sichere Seiten und Anhaenge lokal ...")
    for i, n in enumerate(nodes, 1):
        d = out / n["slug"]
        (d / "attachments").mkdir(parents=True, exist_ok=True)
        (d / "original.html").write_text(n["html"], encoding="utf-8")
        n["dir"], n["atts"] = d, []
        if n.get("synthetic"):
            continue
        try:
            atts = conf.attachments(n["id"])
        except RuntimeError as e:
            errors.append(f"Anhaenge von '{n['title']}' nicht lesbar: {e}")
            continue
        for att in atts:
            target = d / "attachments" / safe_filename(att["title"])
            size = (att.get("extensions") or {}).get("fileSize")
            try:
                if not (target.exists() and size is not None and target.stat().st_size == size):
                    conf.download(att, target)  # bei erneutem Lauf nur fehlende Dateien laden
                n["atts"].append((att["title"], target))
            except Exception as e:
                errors.append(f"Anhang '{att['title']}' von '{n['title']}': {e}")
                print(f"     FEHLER Anhang {att['title']}: {e}", file=sys.stderr)
        if n["atts"]:
            print(f"     [{i}/{len(nodes)}] {n['title']}: {len(n['atts'])} Anhang/Anhaenge")

    # Offline lesbare Kopie (index.html) mit relativen Links
    local_id2url = {n["id"]: f"../{n['slug']}/index.html" for n in nodes}
    local_att2url = {(n["id"], orig): f"../{n['slug']}/attachments/{p.name}" for n in nodes for orig, p in n["atts"]}
    local_conv = Converter(conf, local_id2url, {n["title"]: local_id2url[n["id"]] for n in nodes},
                           local_att2url, keep_images=True)
    local_conv.space_home = {k: local_id2url[v] for k, v in space_home.items()}
    for n in nodes:
        body = frame(n, local_conv.convert(n["html"]), byid, local_id2url,
                     [(o, local_att2url[(n["id"], o)]) for o, _ in n["atts"]])
        (n["dir"] / "index.html").write_text(
            f'<!DOCTYPE html><html lang="de"><head><meta charset="utf-8"><title>{escape(n["title"])}</title>'
            f'</head><body><h1>{escape(n["title"])}</h1>\n{body}</body></html>', encoding="utf-8")
    print(f"     Offline-Kopie: {out / nodes[0]['slug'] / 'index.html'}")

    if args.export_only:
        write_mapping(out, nodes, byid, {})
        if errors:
            (out / "errors.txt").write_text("\n".join(errors), encoding="utf-8")
            print(f"\n{len(errors)} Fehler (Details in {out / 'errors.txt'}).")
            sys.exit(1)
        print("Fertig (nur Export).")
        return

    # 3. Anhaenge nach SharePoint ------------------------------------------
    graph = Graph(args.tenant, args.client_id, args.graph_secret)
    sp = SharePoint(graph, args.sharepoint_site, args.library, args.folder)
    state_file = out / "state.json"
    state = json.loads(state_file.read_text("utf-8")) if state_file.exists() else {"pages": {}, "files": {}}

    def save_state():
        state_file.write_text(json.dumps(state, indent=2, ensure_ascii=False), encoding="utf-8")

    print("3/4  Lade Anhaenge nach SharePoint hoch ...")
    att2url = {}
    for n in nodes:
        for orig, local in n["atts"]:
            key = f"{n['id']}/{orig}"
            try:
                if key not in state["files"] or args.force:
                    state["files"][key] = sp.upload(local, f"{n['slug']}/{local.name}")
                    save_state()
                att2url[(n["id"], orig)] = state["files"][key]
            except Exception as e:  # weiterarbeiten, Fehler am Ende melden
                errors.append(f"Anhang {key}: {e}")
                print(f"     FEHLER {key}: {e}", file=sys.stderr)

    # 4. Seiten anlegen -----------------------------------------------------
    print("4/4  Lege SharePoint-Seiten an ...")
    id2url = {n["id"]: sp.page_url(n["name"]) for n in nodes}
    conv = Converter(conf, id2url, {n["title"]: id2url[n["id"]] for n in nodes}, att2url)
    conv.space_home = {k: id2url[v] for k, v in space_home.items()}
    for i, n in enumerate(nodes, 1):
        if n["id"] in state["pages"]:
            if not args.force:
                print(f"     [{i}/{len(nodes)}] uebersprungen (schon migriert): {n['title']}")
                continue
            try:
                sp.delete_page(state["pages"][n["id"]]["page_id"])
            except Exception as e:
                print(f"     Hinweis: alte Seite nicht geloescht ({e})", file=sys.stderr)
            del state["pages"][n["id"]]
            save_state()
        html = frame(n, conv.convert(n["html"]), byid, id2url,
                     [(o, att2url[(n["id"], o)]) for o, _ in n["atts"] if (n["id"], o) in att2url])
        try:
            page_id = sp.create_page(n["name"], n["title"], html, publish=not args.draft)
            state["pages"][n["id"]] = {"page_id": page_id, "url": id2url[n["id"]], "title": n["title"]}
            save_state()
            print(f"     [{i}/{len(nodes)}] OK  {n['title']}  ->  {id2url[n['id']]}")
        except Exception as e:
            errors.append(f"Seite '{n['title']}' ({n['id']}): {e}")
            print(f"     FEHLER {n['title']}: {e}", file=sys.stderr)

    write_mapping(out, nodes, byid, state["pages"])
    if errors:
        print(f"\n{len(errors)} Fehler (Details in {out / 'errors.txt'}). Erneuter Aufruf setzt fort.")
        (out / "errors.txt").write_text("\n".join(errors), encoding="utf-8")
        sys.exit(1)
    print(f"\nFertig. Einstiegsseite in SharePoint: {id2url[root_id]}")


def write_mapping(out, nodes, byid, pages):
    with open(out / "mapping.csv", "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f, delimiter=";")
        w.writerow(["confluence_id", "titel", "uebergeordnet", "ebene", "confluence_url", "sharepoint_url"])
        for n in nodes:
            parent = byid.get(n["parent"], {}).get("title", "")
            w.writerow([n["id"], n["title"], parent, n["depth"], n["webui"], pages.get(n["id"], {}).get("url", "")])


# --------------------------------------------------------------------------- #
# Eingabemaske (tkinter, in Python enthalten)
# --------------------------------------------------------------------------- #
SETTINGS_FILE = Path.home() / ".confluence2sharepoint.json"   # ohne Token/Secret
DEPTH_MAX = 10              # hoechster Zahlenwert des Schiebereglers
DEPTH_FULL = DEPTH_MAX + 1  # letzte Position = "Full"


def gui():
    try:
        import tkinter as tk
        from tkinter import filedialog, messagebox, scrolledtext, ttk
    except ImportError:
        sys.exit("tkinter fehlt. Linux: 'sudo apt install python3-tk' - oder das Skript mit Argumenten starten "
                 "(siehe --help).")
    import queue
    import threading

    try:
        saved = json.loads(SETTINGS_FILE.read_text("utf-8"))
    except (OSError, ValueError):
        saved = {}

    root = tk.Tk()
    root.title("Confluence → SharePoint Migration")
    root.columnconfigure(0, weight=1)
    root.rowconfigure(4, weight=1)
    v = {}  # Feldname -> tk-Variable

    def field(frame, row, label, key, default="", secret=False, hint=""):
        ttk.Label(frame, text=label).grid(row=row, column=0, sticky="w", padx=6, pady=2)
        v[key] = tk.StringVar(value=default if secret else saved.get(key, default))
        entry = ttk.Entry(frame, textvariable=v[key], width=45, show="•" if secret else "")
        entry.grid(row=row, column=1, sticky="ew", padx=6, pady=2)
        if hint:
            ttk.Label(frame, text=hint, foreground="gray").grid(row=row, column=2, sticky="w", padx=6)
        return entry

    # --- Quelle ---
    src = ttk.LabelFrame(root, text="Source: Confluence")
    src.grid(row=0, column=0, sticky="ew", padx=8, pady=(8, 4))
    src.columnconfigure(1, weight=1)
    field(src, 0, "Confluence base URL", "confluence_url", hint="…atlassian.net/wiki or https://confluence.company.com")
    ttk.Label(src, text="Migrate").grid(row=1, column=0, sticky="w", padx=6, pady=2)
    mode = tk.StringVar(value=saved.get("mode", "space"))
    modes = ttk.Frame(src)
    modes.grid(row=1, column=1, columnspan=2, sticky="w", padx=2, pady=2)
    src_label = ttk.Label(src)
    src_label.grid(row=2, column=0, sticky="w", padx=6, pady=2)
    v["entry"] = tk.StringVar(value=saved.get("entry", ""))
    ttk.Entry(src, textvariable=v["entry"], width=45).grid(row=2, column=1, sticky="ew", padx=6, pady=2)
    src_hint = ttk.Label(src, foreground="gray")
    src_hint.grid(row=2, column=2, sticky="w", padx=6)
    field(src, 3, "User email", "confluence_user", hint="Cloud only; leave empty for Server/DC")
    field(src, 4, "API token / PAT", "confluence_token", os.environ.get("CONFLUENCE_TOKEN", ""), secret=True)

    ttk.Label(src, text="Page tree depth").grid(row=5, column=0, sticky="w", padx=6, pady=(6, 2))
    depth_label = ttk.Label(src, width=40)
    depth_label.grid(row=5, column=2, sticky="w", padx=6)

    def show_depth(_=None):
        d = int(depth.get())
        below = "each top-level page" if mode.get() == "space" else "the entry page"
        depth_label.config(text="Full (all levels)" if d >= DEPTH_FULL
                           else f"{d} level{'s' if d > 1 else ''} below {below}")

    depth = tk.Scale(src, from_=1, to=DEPTH_FULL, orient="horizontal", resolution=1, showvalue=False,
                     command=show_depth)
    depth.set(saved.get("depth", DEPTH_FULL))
    depth.grid(row=5, column=1, sticky="ew", padx=6, pady=(6, 2))

    # --- Ziel ---
    dst = ttk.LabelFrame(root, text="Target: SharePoint Online")
    dst.grid(row=1, column=0, sticky="ew", padx=8, pady=4)
    dst.columnconfigure(1, weight=1)
    target_entries = [
        field(dst, 0, "SharePoint site URL", "sharepoint_site", hint="https://company.sharepoint.com/sites/Wiki"),
        field(dst, 1, "Library (optional)", "library", hint="empty = default library"),
        field(dst, 2, "Folder for attachments", "folder", "Confluence-Anhaenge"),
        field(dst, 3, "Tenant", "tenant", hint="company.onmicrosoft.com or tenant ID"),
        field(dst, 4, "Client ID", "client_id", hint="app registration"),
        field(dst, 5, "Client secret (optional)", "graph_secret", os.environ.get("GRAPH_CLIENT_SECRET", ""),
              secret=True, hint="empty = interactive sign-in"),
    ]

    # --- Optionen ---
    opt = ttk.LabelFrame(root, text="Options")
    opt.grid(row=2, column=0, sticky="ew", padx=8, pady=4)
    opt.columnconfigure(1, weight=1)
    ttk.Label(opt, text="Local output folder").grid(row=0, column=0, sticky="w", padx=6, pady=2)
    v["out"] = tk.StringVar(value=saved.get("out", str(Path.cwd() / "export")))
    ttk.Entry(opt, textvariable=v["out"]).grid(row=0, column=1, sticky="ew", padx=6, pady=2)
    ttk.Button(opt, text="Browse…", command=lambda: v["out"].set(
        filedialog.askdirectory(initialdir=v["out"].get()) or v["out"].get())).grid(row=0, column=2, padx=6)
    ttk.Label(opt, text="Body format").grid(row=1, column=0, sticky="w", padx=6, pady=2)
    v["body_format"] = tk.StringVar(value=saved.get("body_format", "export_view"))
    ttk.Combobox(opt, textvariable=v["body_format"], values=BODY_FORMATS, state="readonly",
                 width=14).grid(row=1, column=1, sticky="w", padx=6, pady=2)
    flags = ttk.Frame(opt)
    flags.grid(row=2, column=0, columnspan=3, sticky="w", padx=2, pady=2)
    b = {k: tk.BooleanVar(value=saved.get(k, k == "export_only")) for k in ("export_only", "draft", "force")}

    def toggle_target():
        for e in target_entries:
            e.config(state="disabled" if b["export_only"].get() else "normal")

    ttk.Checkbutton(flags, text="Test run only (local export, nothing written to SharePoint)",
                    variable=b["export_only"], command=toggle_target).pack(anchor="w")
    ttk.Checkbutton(flags, text="Create pages as drafts (do not publish)", variable=b["draft"]).pack(anchor="w")
    b["include_blogposts"] = tk.BooleanVar(value=saved.get("include_blogposts", True))
    blog_check = ttk.Checkbutton(flags, text="Include blog posts (entire space only)",
                                 variable=b["include_blogposts"])
    blog_check.pack(anchor="w")
    ttk.Checkbutton(flags, text="Re-create pages that were already migrated", variable=b["force"]).pack(anchor="w")
    toggle_target()

    def switch_mode():
        space_mode = mode.get() == "space"
        src_label.config(text="Space (key or URL)" if space_mode else "Entry page (URL or ID)")
        src_hint.config(text="e.g. TEAM, or any URL from the space" if space_mode
                        else "URL of the page in the browser, or page ID")
        blog_check.config(state="normal" if space_mode else "disabled")
        show_depth()

    ttk.Radiobutton(modes, text="Entire space", value="space", variable=mode,
                    command=switch_mode).pack(side="left", padx=4)
    ttk.Radiobutton(modes, text="Page tree from an entry page", value="tree", variable=mode,
                    command=switch_mode).pack(side="left", padx=12)
    switch_mode()

    # --- Start + Protokoll ---
    bar = ttk.Frame(root)
    bar.grid(row=3, column=0, sticky="ew", padx=8, pady=4)
    status = ttk.Label(bar, text="")
    status.pack(side="right")
    log = scrolledtext.ScrolledText(root, height=14, font=("TkFixedFont", 9))
    log.grid(row=4, column=0, sticky="nsew", padx=8, pady=(0, 8))
    q = queue.Queue()

    class QueueWriter:
        def write(self, s):
            q.put(s)

        def flush(self):
            pass

    def worker(ns):
        old = sys.stdout, sys.stderr
        sys.stdout = sys.stderr = QueueWriter()
        result = "Done."
        try:
            run(ns)
        except SystemExit as e:
            if e.code not in (None, 0):
                result = e.code if isinstance(e.code, str) else "Finished with errors (see log)."
        except Exception as e:  # unerwartete Fehler im Protokoll anzeigen
            result = f"Error: {e}"
        finally:
            sys.stdout, sys.stderr = old
            q.put(("END", result))

    def poll():
        try:
            while True:
                item = q.get_nowait()
                if isinstance(item, tuple):
                    log.insert("end", f"\n{item[1]}\n")
                    status.config(text=item[1][:80])
                    start_btn.config(state="normal")
                else:
                    log.insert("end", item)
                log.see("end")
        except queue.Empty:
            pass
        root.after(100, poll)

    def start():
        val = {k: var.get().strip() for k, var in v.items()}
        missing = [n for n, k in (("Confluence base URL", "confluence_url"), (src_label.cget("text"), "entry"),
                                  ("API token / PAT", "confluence_token")) if not val[k]]
        if not b["export_only"].get():
            missing += [n for n, k in (("SharePoint site URL", "sharepoint_site"), ("Tenant", "tenant"),
                                       ("Client ID", "client_id")) if not val[k]]
        if missing:
            messagebox.showwarning("Missing input", "Please fill in:\n• " + "\n• ".join(missing))
            return
        d = int(depth.get())
        ns = argparse.Namespace(
            space=val["entry"] if mode.get() == "space" else None,
            entry=val["entry"] if mode.get() != "space" else None, confluence_url=val["confluence_url"],
            include_blogposts=b["include_blogposts"].get(),
            confluence_user=val["confluence_user"] or None, confluence_token=val["confluence_token"],
            body_format=val["body_format"], max_depth=-1 if d >= DEPTH_FULL else d, out=val["out"] or "export",
            export_only=b["export_only"].get(), sharepoint_site=val["sharepoint_site"],
            library=val["library"] or None, folder=val["folder"] or "Confluence-Anhaenge",
            tenant=val["tenant"], client_id=val["client_id"], graph_secret=val["graph_secret"] or None,
            draft=b["draft"].get(), force=b["force"].get())
        # Einstellungen ohne Geheimnisse merken
        keep = {k: x for k, x in val.items() if k not in ("confluence_token", "graph_secret")}
        keep.update({k: x.get() for k, x in b.items()}, depth=d, mode=mode.get())
        try:
            SETTINGS_FILE.write_text(json.dumps(keep, indent=2), encoding="utf-8")
        except OSError:
            pass
        log.delete("1.0", "end")
        status.config(text="Running…")
        start_btn.config(state="disabled")
        threading.Thread(target=worker, args=(ns,), daemon=True).start()

    start_btn = ttk.Button(bar, text="Start", command=start)
    start_btn.pack(side="left")
    ttk.Button(bar, text="Close", command=root.destroy).pack(side="left", padx=6)
    root.after(100, poll)
    root.mainloop()


if __name__ == "__main__":
    main()
