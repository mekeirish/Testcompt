# Magistra : préparer un cours magistral, le projeter et le piloter depuis le téléphone.
#
# Deux serveurs séparés :
#   - local  (127.0.0.1) : l'interface du PC, les cours, les médias, les réglages de fenêtre
#   - salle  (réseau)    : la page du téléphone, ouverte par un QR code à usage unique,
#                          et pour les étudiants le vote et le PDF quand internet manque
import base64
import colorsys
import copy
import ctypes
import hashlib
import hmac
import io
import json
import math
import mimetypes
import os
import pathlib
import queue
import re
import secrets
import shutil
import socket
import struct
import subprocess
import sys
import tempfile
import threading
import time
import urllib.error
import urllib.request
import zipfile
from html import escape
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import parse_qs, quote, unquote, urlsplit

import docx
import docx.table
import pptx
import pypdfium2 as pdfium
import segno
import webview
from lxml import etree
from PIL import Image
from pptx.enum.shapes import MSO_SHAPE_TYPE, PP_PLACEHOLDER

HTML_PAGE = {{HTML_PAGE}}
# Petite page légère des étudiants, la même que celle du Worker
STUDENT_PAGE = r"""<!DOCTYPE html>
<html lang="fr">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Vote</title>
<link rel="icon" href="data:,">
<style>
* { box-sizing: border-box; }
body { margin: 0; min-height: 100vh; background: #17362F; color: #F3F2E9; font: 18px/1.45 system-ui, "Segoe UI", Roboto, sans-serif; }
main { max-width: 560px; margin: 0 auto; padding: 28px 18px 40px; }
h1 { font-size: 26px; line-height: 1.2; margin: 0 0 20px; overflow-wrap: anywhere; }
p { color: #B4C8BF; }
button { display: flex; align-items: center; gap: 14px; width: 100%; min-height: 62px; margin-bottom: 12px; padding: 10px 16px; border: 3px solid transparent; border-radius: 16px; background: #23493F; color: inherit; font: inherit; text-align: start; cursor: pointer; overflow-wrap: anywhere; }
button b { flex: none; width: 38px; height: 38px; border-radius: 50%; background: #17362F; display: grid; place-items: center; }
button.on { border-color: #F2C94C; }
button.on b { background: #F2C94C; color: #1D1A0C; }
button:disabled { opacity: .55; }
#more { justify-content: center; background: none; border-color: #3F645A; }
</style>
</head>
<body>
<main>
<h1 id="question" dir="auto"></h1>
<div id="options"></div>
<p id="note" role="status"></p>
<button id="more" type="button" hidden></button>
</main>
<script>
// Langue du téléphone de l'étudiant : arabe, français, sinon anglais
const WORDS = {
  'Chargement…': ['جارٍ التحميل…', 'Loading…'],
  'Ce vote n\'existe plus': ['هذا التصويت لم يعد متاحًا', 'This vote is no longer available'],
  'Scannez le code affiché à l\'écran.': ['امسح الرمز الظاهر على الشاشة.', 'Scan the code shown on the screen.'],
  'Pas encore de nouvelle question.': ['لا يوجد سؤال جديد بعد.', 'No new question yet.'],
  'Touchez votre réponse.': ['اضغط على إجابتك.', 'Tap your answer.'],
  'Le vote est fermé. Attendez la prochaine question.': ['أُغلق التصويت. انتظر السؤال التالي.', 'The vote is closed. Wait for the next question.'],
  'Envoi…': ['جارٍ الإرسال…', 'Sending…'],
  'Le vote est fermé.': ['أُغلق التصويت.', 'The vote is closed.'],
  'Réponse enregistrée. Vous pouvez la changer tant que le vote est ouvert.': ['تم تسجيل إجابتك. يمكنك تغييرها ما دام التصويت مفتوحًا.', 'Answer saved. You can change it while the vote is open.'],
  'Envoi impossible. Vérifiez votre connexion et réessayez.': ['تعذّر الإرسال. تحقق من اتصالك وأعد المحاولة.', 'It could not be sent. Check your connection and try again.'],
  'Question suivante': ['السؤال التالي', 'Next question'],
  'Question': ['سؤال', 'Question']
};
const system = (navigator.language || '').slice(0, 2);
const lang = system === 'ar' || system === 'fr' ? system : 'en';
const t = text => lang === 'fr' ? text : WORDS[text][lang === 'ar' ? 0 : 1];
document.documentElement.lang = lang;
document.documentElement.dir = lang === 'ar' ? 'rtl' : 'ltr';
const code = location.pathname.split('/').pop();
const note = document.getElementById('note');
const more = document.getElementById('more');
more.textContent = t('Question suivante');
document.getElementById('question').textContent = t('Chargement…');
let voter = '';
let current = null;
try { voter = localStorage.getItem('magistra-votant') || ''; } catch (error) { voter = ''; }
if (!voter) {
  voter = Array.from(crypto.getRandomValues(new Uint8Array(12)), n => n.toString(16).padStart(2, '0')).join('');
  try { localStorage.setItem('magistra-votant', voter); } catch (error) { note.textContent = ''; }
}
async function load() {
  let poll = null;
  try {
    const answer = await fetch('/api/poll?code=' + encodeURIComponent(code), { cache: 'no-store' });
    poll = answer.ok ? await answer.json() : null;
  } catch (error) { poll = null; }
  if (!poll) return show(t('Ce vote n\'existe plus'), [], t('Scannez le code affiché à l\'écran.'));
  if (current && current.n === poll.n && current.open === poll.open) return note.textContent = poll.open ? note.textContent : t('Pas encore de nouvelle question.');
  current = poll;
  show(poll.question || t('Question'), poll.open ? poll.options : [], t(poll.open ? 'Touchez votre réponse.' : 'Le vote est fermé. Attendez la prochaine question.'));
}
function show(question, options, text) {
  document.getElementById('question').textContent = question;
  note.textContent = text;
  more.hidden = options.length > 0;
  document.getElementById('options').replaceChildren(...options.map((option, i) => {
    const button = document.createElement('button');
    const letter = document.createElement('b');
    const label = document.createElement('span');
    button.type = 'button';
    letter.textContent = String.fromCharCode(65 + i);
    label.textContent = option;
    label.dir = 'auto';
    button.append(letter, label);
    button.onclick = () => vote(i, button);
    return button;
  }));
}
async function vote(choice, button) {
  note.textContent = t('Envoi…');
  try {
    const answer = await fetch('/api/vote', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ code, n: current.n, voter, choice }) });
    if (answer.status === 409) { note.textContent = t('Le vote est fermé.'); more.hidden = false; return; }
    if (!answer.ok) throw new Error();
    document.querySelectorAll('#options button').forEach(one => one.classList.toggle('on', one === button));
    note.textContent = t('Réponse enregistrée. Vous pouvez la changer tant que le vote est ouvert.');
    more.hidden = false;
  } catch (error) {
    note.textContent = t('Envoi impossible. Vérifiez votre connexion et réessayez.');
  }
}
more.onclick = load;
document.addEventListener('visibilitychange', () => { if (document.visibilityState === 'visible') load(); });
load();
</script>
</body>
</html>"""

APP = "Magistra"
LOCAL_PORT = 48110
ROOM_PORT = 48120
DATA = os.path.join(os.environ.get("APPDATA") or os.path.expanduser("~"), APP)
COURSES = os.path.join(DATA, "cours")
TRASH = os.path.join(DATA, "corbeille")
KEY = secrets.token_urlsafe(24)
# Worker Cloudflare (votes et PDF par la 4G). S'il ne répond pas, tout passe par le réseau du PC.
RELAY = "https://magistra-etudiants.mmm1747lb.workers.dev"

COURSE_ID = re.compile(r"^[a-z0-9]{6,24}$")
MEDIA_NAME = re.compile(r"^[a-f0-9]{12}\.[a-z0-9]{2,5}$")
MEDIA_TYPES = {
    "png": "image/png", "jpg": "image/jpeg", "jpeg": "image/jpeg", "gif": "image/gif",
    "webp": "image/webp", "svg": "image/svg+xml", "bmp": "image/bmp", "avif": "image/avif",
    "pdf": "application/pdf",
    "mp4": "video/mp4", "m4v": "video/mp4", "mov": "video/mp4", "webm": "video/webm", "ogv": "video/ogg",
    "mp3": "audio/mpeg", "wav": "audio/wav", "m4a": "audio/mp4", "aac": "audio/aac",
    "ogg": "audio/ogg", "oga": "audio/ogg", "opus": "audio/ogg", "flac": "audio/flac",
}
WINDOWS = sys.platform == "win32"


class Problem(Exception):
    """Erreur dont le texte est destiné à l'utilisateur."""


# ---------------------------------------------------------------- Cours sur disque

store_lock = threading.RLock()


def course_dir(course_id):
    if not COURSE_ID.match(str(course_id or "")):
        raise Problem("Cours inconnu.")
    return os.path.join(COURSES, course_id)


def media_dir(course_id):
    return os.path.join(course_dir(course_id), "media")


def read_course(course_id):
    folder = course_dir(course_id)
    # La copie de secours sert si le PC s'est éteint pendant une écriture
    for name in ("cours.json", "cours.bak.json"):
        try:
            with open(os.path.join(folder, name), encoding="utf-8") as file:
                return json.load(file)
        except (OSError, ValueError):
            continue
    raise Problem("Ce cours est introuvable ou illisible.")


def write_course(course):
    if not isinstance(course, dict) or not isinstance(course.get("slides"), list):
        raise Problem("Cours invalide.")
    folder = course_dir(course.get("id"))
    path = os.path.join(folder, "cours.json")
    with store_lock:
        os.makedirs(os.path.join(folder, "media"), exist_ok=True)
        temp = path + ".tmp"
        with open(temp, "w", encoding="utf-8") as file:
            json.dump(course, file, ensure_ascii=False)
            file.flush()
            os.fsync(file.fileno())
        if os.path.exists(path):
            shutil.copyfile(path, os.path.join(folder, "cours.bak.json"))
        os.replace(temp, path)


def list_courses():
    result = []
    for course_id in os.listdir(COURSES):
        try:
            course = read_course(course_id)
        except Problem:
            continue
        slides = course.get("slides") or []
        result.append({
            "id": course_id,
            "title": course.get("title") or "",
            "theme": course.get("theme"),
            "updated": course.get("updated") or 0,
            "count": len(slides),
            "first": slides[0] if slides else None,
        })
    result.sort(key=lambda item: item["updated"], reverse=True)
    return result


def used_media(course):
    return set(re.findall(r"[a-f0-9]{12}\.[a-z0-9]{2,5}", json.dumps(course)))


def clean_media(course):
    """Retire les fichiers qui ne sont plus dans le cours depuis plus d'un jour."""
    folder = media_dir(course["id"])
    keep = used_media(course)
    if not os.path.isdir(folder):
        return
    for name in os.listdir(folder):
        path = os.path.join(folder, name)
        try:
            if name not in keep and time.time() - os.path.getmtime(path) > 86400:
                os.remove(path)
        except OSError:
            pass


def clean_trash():
    for name in os.listdir(TRASH):
        path = os.path.join(TRASH, name)
        try:
            if time.time() - float(name.rsplit("-", 1)[1]) > 30 * 86400:
                shutil.rmtree(path, ignore_errors=True)
        except (IndexError, ValueError):
            pass


def export_course(course_id, path):
    course = read_course(course_id)
    folder = media_dir(course_id)
    temp = path + ".tmp"
    with zipfile.ZipFile(temp, "w", zipfile.ZIP_STORED, allowZip64=True) as archive:
        archive.writestr("cours.json", json.dumps(course, ensure_ascii=False))
        for name in sorted(used_media(course)):
            source = os.path.join(folder, name)
            if os.path.isfile(source):
                archive.write(source, "media/" + name)
    os.replace(temp, path)


def import_course(path):
    try:
        with zipfile.ZipFile(path) as archive:
            course = json.loads(archive.read("cours.json").decode("utf-8"))
            if not isinstance(course.get("slides"), list):
                raise ValueError
            course["id"] = secrets.token_hex(6)
            course["updated"] = int(time.time() * 1000)
            os.makedirs(media_dir(course["id"]), exist_ok=True)
            for info in archive.infolist():
                name = info.filename.replace("\\", "/")
                if name.startswith("media/") and MEDIA_NAME.match(name[6:]):
                    with archive.open(info) as source, open(os.path.join(media_dir(course["id"]), name[6:]), "wb") as target:
                        shutil.copyfileobj(source, target)
    except (KeyError, ValueError, AttributeError, zipfile.BadZipFile):
        raise Problem("Ce fichier n'est pas un cours Magistra.")
    write_course(course)
    return course["id"]


# ---------------------------------------------------------------- Imports : PDF, PowerPoint, Word

SLIDE_W, SLIDE_H = 1920, 1080
OFFICE_TYPES = ("pptx", "ppsx", "pptm", "potx", "ppt", "pps", "odp")
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
P14 = "{http://schemas.microsoft.com/office/powerpoint/2010/main}"
pdf_lock = threading.Lock()  # PDFium ne supporte pas deux appels en même temps


def html_escape(text):
    return escape(text or "", quote=False)


def new_id():
    return secrets.token_hex(6)


def hidden_run(command, seconds, env=None):
    """Lance un programme sans fenêtre et attend sa fin."""
    return subprocess.run(
        command, stdin=subprocess.DEVNULL, stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=seconds,
        env=dict(os.environ, **(env or {})), creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
    )


def find_program(*places):
    """Premier programme trouvé, dans les dossiers habituels de Windows ou dans le PATH."""
    roots = [os.environ.get(name) for name in ("ProgramFiles", "ProgramFiles(x86)", "ProgramW6432", "LOCALAPPDATA")]
    for place in places:
        for root in roots:
            path = os.path.join(root, place) if root else ""
            if path and os.path.isfile(path):
                return path
        found = shutil.which(place.rsplit("\\", 1)[-1].replace(".exe", ""))
        if found:
            return found
    return None


def has_powerpoint():
    if not WINDOWS:
        return False
    import winreg
    try:
        winreg.CloseKey(winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, r"PowerPoint.Application\CLSID"))
        return True
    except OSError:
        return False


def find_libreoffice():
    return find_program(r"LibreOffice\program\soffice.exe")


def slide_data(elements=None, **extra):
    return dict({"id": new_id(), "bg": None, "img": None, "notes": "", "els": elements or []}, **extra)


def save_picture(image, folder, quality=90):
    """Enregistre une image : JPEG, ou PNG si elle est transparente."""
    image.load()
    alpha = image.mode in ("RGBA", "LA", "PA") or "transparency" in image.info
    if alpha:
        image = image.convert("RGBA")
        alpha = image.getextrema()[3][0] < 255
    if max(image.size) > 3200:
        image.thumbnail((3200, 3200), Image.LANCZOS)
    name = new_id() + (".png" if alpha else ".jpg")
    path = os.path.join(folder, name)
    if alpha:
        image.save(path)
    else:
        image.convert("RGB").save(path, quality=quality, subsampling=0)
    return name


def picture_slide(image, folder, **extra):
    """Une slide faite d'une seule image, avec un fond de la couleur de ses bords."""
    image = image.convert("RGB")
    width, height = image.size
    scale = min(SLIDE_W / width, SLIDE_H / height)
    w, h = round(width * scale), round(height * scale)
    corners = [image.getpixel(at) for at in ((2, 2), (width - 3, 2), (2, height - 3), (width - 3, height - 3))]
    same = all(max(abs(a - b) for a, b in zip(corners[0], other)) < 24 for other in corners)
    element = {
        "id": new_id(), "type": "image", "x": (SLIDE_W - w) // 2, "y": (SLIDE_H - h) // 2, "w": w, "h": h,
        "src": save_picture(image, folder), "fit": "contain",
    }
    return slide_data([element], bg="#%02X%02X%02X" % corners[0] if same else "#FFFFFF", **extra)


def import_pdf(path, folder, job):
    slides = []
    with pdf_lock:
        try:
            document = pdfium.PdfDocument(path)
        except pdfium.PdfiumError:
            raise Problem("Ce PDF est abîmé ou protégé par un mot de passe.")
        try:
            job.total = len(document)
            for index in range(len(document)):
                page = document[index]
                width, height = page.get_size()
                image = page.render(scale=min(2560 / width, 1800 / height)).to_pil()
                text = page.get_textpage()
                lines = [line.strip() for line in text.get_text_bounded().splitlines() if len(line.strip()) > 2]
                text.close()
                slides.append(picture_slide(image, folder, label=lines[0][:80] if lines else ""))
                page.close()
                job.done = index + 1
        finally:
            document.close()
    if not slides:
        raise Problem("Ce PDF ne contient aucune page.")
    return {"slides": slides, "skipped": 0}


# ---------- PowerPoint, version fidèle : chaque slide devient une image

POWERPOINT_SCRIPT = r"""
$ErrorActionPreference = 'Stop'
$app = New-Object -ComObject PowerPoint.Application
$before = $app.Presentations.Count
$deck = $app.Presentations.Open($env:MAGISTRA_IN, -1, 0, 0)
try {
  $width = 2560
  $height = [int]($width * $deck.PageSetup.SlideHeight / $deck.PageSetup.SlideWidth)
  foreach ($slide in $deck.Slides) {
    $slide.Export((Join-Path $env:MAGISTRA_OUT ('{0:D4}.png' -f $slide.SlideIndex)), 'PNG', $width, $height)
  }
} finally {
  $deck.Close()
  if ($before -eq 0) { $app.Quit() }
}
"""


def pictures_by_powerpoint(path, out, job):
    try:
        hidden_run(
            ["powershell", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-Command", POWERPOINT_SCRIPT],
            600, {"MAGISTRA_IN": os.path.abspath(path), "MAGISTRA_OUT": out},
        )
    except (OSError, subprocess.TimeoutExpired):
        return []
    return [Image.open(os.path.join(out, name)) for name in sorted(os.listdir(out)) if name.endswith(".png")]


def pictures_by_libreoffice(path, out, job):
    program = find_libreoffice()
    if not program:
        return []
    options = 'pdf:impress_pdf_Export:{"ExportHiddenSlides":{"type":"boolean","value":"true"}}'
    try:
        hidden_run([program, "-env:UserInstallation=" + pathlib.Path(out, "profil").as_uri(), "--headless", "--convert-to", options, "--outdir", out, path], 600)
    except (OSError, subprocess.TimeoutExpired):
        return []
    found = [name for name in os.listdir(out) if name.endswith(".pdf")]
    if not found:
        return []
    with pdf_lock:
        document = pdfium.PdfDocument(os.path.join(out, found[0]))
        images = []
        for index in range(len(document)):
            page = document[index]
            images.append(page.render(scale=2560 / page.get_size()[0]).to_pil())
            page.close()
        document.close()
    return images


def import_office_pictures(path, folder, job):
    details = None
    if path.lower().endswith((".pptx", ".ppsx", ".pptm", ".potx")):
        try:
            details = PowerPointReader(path, folder)
        except Exception:
            details = None
    with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as out:
        job.step = "PowerPoint prépare les slides…"
        images = pictures_by_powerpoint(path, out, job) if has_powerpoint() else []
        if not images:
            images = pictures_by_libreoffice(path, out, job)
        if not images:
            raise Problem("Ce PC n'a pas pu lire la présentation. Dans PowerPoint, enregistrez-la en PDF puis importez le PDF.")
        job.step = ""
        job.total = len(images)
        slides = []
        infos = details.infos() if details else []
        if len(infos) != len(images):
            infos = [info for info in infos if not info["off"]]
        for index, image in enumerate(images):
            info = infos[index] if len(infos) == len(images) else {}
            slide = picture_slide(image, folder, label=info.get("label", ""), notes=info.get("notes", ""), off=info.get("off", False))
            # Une image ne bouge pas : les vidéos sont reposées par-dessus, au même endroit
            slide["els"].extend(info["videos"]() if info else [])
            slides.append(slide)
            image.close()
            job.done = index + 1
    return {"slides": slides, "skipped": 0}


# ---------- PowerPoint, version modifiable : textes, listes, tableaux et images

class PowerPointReader:
    """Lit un .pptx et refait ses slides avec les éléments de Magistra."""

    def __init__(self, path, folder):
        try:
            self.deck = pptx.Presentation(path)
        except Exception:
            raise Problem("Ce fichier PowerPoint n'est pas lisible.")
        self.folder = folder
        self.skipped = 0
        width, height = self.deck.slide_width, self.deck.slide_height
        self.scale = min(SLIDE_W / width, SLIDE_H / height)
        self.left = (SLIDE_W - width * self.scale) / 2
        self.top = (SLIDE_H - height * self.scale) / 2
        self.themes = {}

    # ----- Couleurs du thème
    def theme(self, slide):
        master = slide.slide_layout.slide_master
        key = master.part.partname
        if key in self.themes:
            return self.themes[key]
        colors = {}
        for relation in master.part.rels.values():
            if relation.reltype.endswith("/theme"):
                scheme = etree.fromstring(relation.target_part.blob).find(".//" + A + "clrScheme")
                for item in scheme if scheme is not None else []:
                    value = item[0].get("lastClr") or item[0].get("val")
                    colors[item.tag.replace(A, "")] = value
        mapping = master._element.find(P + "clrMap")
        for name, target in (mapping.attrib if mapping is not None else {}).items():
            colors[name] = colors.get(target, colors.get(name))
        self.themes[key] = colors
        return colors

    def color(self, holder, theme):
        """Couleur « #RRGGBB » d'un <a:solidFill>, ou None."""
        fill = holder if holder is not None and holder.tag == A + "solidFill" else (holder.find(A + "solidFill") if holder is not None else None)
        if fill is None or not len(fill):
            return None
        node = fill[0]
        value = node.get("lastClr") or node.get("val")
        if node.tag == A + "schemeClr":
            value = theme.get(value)
        if not value or not re.match(r"^[0-9A-Fa-f]{6}$", value):
            return None
        red, green, blue = (int(value[i:i + 2], 16) / 255 for i in (0, 2, 4))
        hue, light, strong = colorsys.rgb_to_hls(red, green, blue)
        for change in node:
            amount = int(change.get("val") or 0) / 100000
            if change.tag == A + "lumMod":
                light *= amount
            elif change.tag == A + "lumOff":
                light += amount
            elif change.tag == A + "shade":
                light *= amount
            elif change.tag == A + "tint":
                light = light * amount + 1 - amount
        rgb = colorsys.hls_to_rgb(hue, min(1, max(0, light)), strong)
        return "#%02X%02X%02X" % tuple(round(part * 255) for part in rgb)

    def background(self, slide, theme):
        """Renvoie la couleur et l'image de fond de la slide."""
        for source in (slide, slide.slide_layout, slide.slide_layout.slide_master):
            node = source._element.find(".//" + P + "bg")
            if node is None:
                continue
            blip = node.find(".//" + A + "blip")
            if blip is not None and blip.get(R + "embed"):
                try:
                    return "#FFFFFF", save_picture(Image.open(io.BytesIO(source.part.related_part(blip.get(R + "embed")).blob)), self.folder)
                except Exception:
                    pass
            color = self.color(node.find(P + "bgPr"), theme)
            stop = node.find(".//" + A + "gs")
            reference = node.find(P + "bgRef")
            if not color and stop is not None:
                wrapper = etree.Element(A + "solidFill")
                wrapper.append(copy.deepcopy(stop[0]))
                color = self.color(wrapper, theme)
            if not color and reference is not None and len(reference):
                wrapper = etree.Element(A + "solidFill")
                wrapper.append(copy.deepcopy(reference[0]))
                color = self.color(wrapper, theme)
            if color:
                return color, None
        return "#FFFFFF", None

    # ----- Styles hérités : forme, puis mise en page, puis masque
    def parents(self, shape, slide):
        chain = [shape._element]
        if not shape.is_placeholder:
            return chain
        kind, index = shape.placeholder_format.type, shape.placeholder_format.idx
        titles = (PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE)
        for other in slide.slide_layout.placeholders:
            if other.placeholder_format.idx == index:
                chain.append(other._element)
        for other in slide.slide_layout.slide_master.placeholders:
            same = other.placeholder_format.type
            if same == kind or (kind in titles and same in titles) or (kind not in titles and same == PP_PLACEHOLDER.BODY):
                chain.append(other._element)
                break
        return chain

    def styles(self, shape, slide, level):
        """Propriétés de paragraphe et de lettres, de la plus précise à la plus générale."""
        name = "%slvl%dpPr" % (A, level + 1)
        found = []
        for element in self.parents(shape, slide):
            style = element.find(".//" + A + "lstStyle")
            node = style.find(name) if style is not None else None
            if node is not None:
                found.append(node)
        if shape.is_placeholder:
            title = shape.placeholder_format.type in (PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE)
            node = slide.slide_layout.slide_master._element.find("%stxStyles/%s%s/%s" % (P, P, "titleStyle" if title else "bodyStyle", name))
            if node is not None:
                found.append(node)
        return found

    def read_text(self, shape, slide, theme, dark):
        """Renvoie les paragraphes (html, niveau, puce) et le style général du texte."""
        body = shape.text_frame._txBody
        fit = body.find(".//" + A + "normAutofit")
        shrink = int(fit.get("fontScale") or 100000) / 100000 if fit is not None else 1
        base = None
        lines = []
        for paragraph in shape.text_frame.paragraphs:
            level = min(paragraph.level or 0, 8)
            styles = self.styles(shape, slide, level)
            own = paragraph._p.find(A + "pPr")
            chain = ([own] if own is not None else []) + styles
            letters = [node.find(A + "defRPr") for node in styles]
            letters = [node for node in letters if node is not None]
            html = ""
            for node in paragraph._p:
                if node.tag == A + "br":
                    html += "<br>"
                if node.tag not in (A + "r", A + "fld"):
                    continue
                own_style = node.find(A + "rPr")
                look = ([own_style] if own_style is not None else []) + letters
                first = lambda name, default=None: next((item.get(name) for item in look if item.get(name) is not None), default)
                style = {
                    "size": int(first("sz", 1800)) / 100 * shrink,
                    "color": next((found for found in (self.color(item, theme) for item in look) if found), None) or dark,
                    "b": first("b") in ("1", "true"), "i": first("i") in ("1", "true"),
                    "u": first("u", "none") not in ("none", ""),
                }
                if base is None:
                    base = dict(style, align=next((item.get("algn") for item in chain if item.get("algn")), None))
                text = node.find(A + "t")
                part = html_escape(text.text or "") if text is not None else ""
                shift = int(first("baseline", "0").rstrip("%") or 0)
                for on, tag in ((style["b"] != base["b"] and style["b"], "b"), (style["i"] and not base["i"], "i"), (style["u"] and not base["u"], "u"), (shift > 0, "sup"), (shift < 0, "sub")):
                    part = "<%s>%s</%s>" % (tag, part, tag) if on and part else part
                if style["color"] != base["color"] and part.strip():
                    part = '<span style="color: %s">%s</span>' % (style["color"], part)
                html += part
            bullet = next((name for name in (self.bullet(node) for node in chain) if name), None)
            lines.append({"html": html.strip(), "lvl": min(level, 2), "bullet": bullet or "none"})
        while lines and not lines[-1]["html"]:
            lines.pop()
        return lines, base

    def bullet(self, node):
        for tag, name in (("buNone", "none"), ("buAutoNum", "numero"), ("buChar", "puce"), ("buBlip", "puce")):
            if node.find(A + tag) is not None:
                return name
        return None

    def alignment(self, value, lines):
        """Gauche et droite deviennent début et fin : l'inverse pour un texte arabe."""
        arabic = re.search(r"[\u0590-\u08FF]", "".join(line["html"] for line in lines))
        sides = {"l": "end", "r": "start"} if arabic else {"r": "end"}
        return dict(sides, ctr="center", just="justify").get(value, "start")

    def anchor(self, shape, slide):
        for element in self.parents(shape, slide):
            node = element.find(".//" + A + "bodyPr")
            if node is not None and node.get("anchor"):
                return node.get("anchor")
        return "t"

    # ----- Éléments
    def place(self, shape, frame):
        """Position en pixels de la slide ; « frame » vient des groupes."""
        ratio_x, ratio_y, move_x, move_y = frame
        x, y = (shape.left or 0) * ratio_x + move_x, (shape.top or 0) * ratio_y + move_y
        return {
            "x": round(self.left + x * self.scale), "y": round(self.top + y * self.scale),
            "w": max(8, round((shape.width or 0) * ratio_x * self.scale)), "h": max(0, round((shape.height or 0) * ratio_y * self.scale)),
        }

    def text_elements(self, shape, box, slide, theme, dark):
        lines, base = self.read_text(shape, slide, theme, dark)
        if not lines or base is None:
            return []
        size = max(12, round(base["size"] * 12700 * self.scale))
        look = {"size": size, "color": base["color"], "align": self.alignment(base["align"], lines)}
        look.update({name: True for name in ("b", "i", "u") if base[name]})
        margin = 12
        width = max(60, box["w"] - margin * 2)
        filled = [line for line in lines if line["html"]]
        title = shape.is_placeholder and shape.placeholder_format.type in (PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE)
        marked = [line for line in filled if line["bullet"] != "none"]
        if len(marked) > len(filled) / 2 and not title:
            element = dict(look, type="list", marker=marked[0]["bullet"], gap=round(size * .4), items=[{"html": line["html"], "lvl": line["lvl"]} for line in filled])
            height = sum(1.35 * size * max(1, math.ceil(len(plain_text(line["html"])) * size * .5 / width)) + size * .4 for line in filled)
        else:
            if title and base["b"]:
                look["font"] = "titre"
            html = lines[0]["html"] if len(lines) == 1 else "".join("<div>%s</div>" % (line["html"] or "<br>") for line in lines)
            element = dict(look, type="text", html=html)
            height = sum(1.3 * size * max(1, math.ceil(len(plain_text(line["html"])) * size * .5 / width)) for line in lines)
        free = box["h"] - height
        shift = {"ctr": free / 2, "b": free - margin}.get(self.anchor(shape, slide), margin)
        element.update(id=new_id(), x=box["x"] + margin, y=round(box["y"] + max(0, shift)), w=width, h=round(height))
        return [element]

    def shape_element(self, shape, box, theme):
        """Fond et contour d'une forme simple."""
        properties = shape._element.find(P + "spPr")
        if properties is None:
            return []
        style = shape._element.find(P + "style")
        fill = self.color(properties, theme)
        line = properties.find(A + "ln")
        stroke = self.color(line, theme) if line is not None else None
        if style is not None:
            for name, tag in (("fillRef", "fill"), ("lnRef", "line")):
                reference = style.find(A + name)
                if reference is None or not len(reference) or reference.get("idx") == "0":
                    continue
                wrapper = etree.Element(A + "solidFill")
                wrapper.append(copy.deepcopy(reference[0]))
                if tag == "fill" and not fill and properties.find(A + "noFill") is None:
                    fill = self.color(wrapper, theme)
                if tag == "line" and not stroke and (line is None or line.find(A + "noFill") is None):
                    stroke = self.color(wrapper, theme)
        if not fill and not stroke:
            return []
        geometry = properties.find(A + "prstGeom")
        name = geometry.get("prst") if geometry is not None else "rect"
        width = max(2, round(int(line.get("w") or 12700) * self.scale)) if line is not None else max(2, round(12700 * self.scale))
        return [dict(box, id=new_id(), type="shape", kind="ellipse" if name == "ellipse" else "rect", fill=fill, stroke=stroke, sw=width if stroke else 0,
                     radius=round(min(box["w"], box["h"]) * .16) if name.startswith("round") else 0)]

    def line_element(self, shape, box, theme):
        properties = shape._element.find(P + "spPr")
        line = properties.find(A + "ln")
        stroke = self.color(line, theme) if line is not None else None
        reference = shape._element.find(P + "style/" + A + "lnRef")
        if not stroke and reference is not None and len(reference):
            wrapper = etree.Element(A + "solidFill")
            wrapper.append(copy.deepcopy(reference[0]))
            stroke = self.color(wrapper, theme)
        ends = {name: line is not None and line.find(A + name) is not None and line.find(A + name).get("type") not in (None, "none") for name in ("headEnd", "tailEnd")}
        frame = properties.find(A + "xfrm")
        flip_x, flip_y = (frame is not None and frame.get(name) in ("1", "true") for name in ("flipH", "flipV"))
        reverse = flip_x != (ends["headEnd"] and not ends["tailEnd"])
        return [dict(box, id=new_id(), type="shape", kind="arrow" if any(ends.values()) else "line", fill=None, stroke=stroke or "acc",
                     sw=max(3, round(int(line.get("w") or 12700) * self.scale)) if line is not None else 4, dir="u" if flip_x != flip_y else "d", rev=reverse)]

    def picture_element(self, shape, box):
        try:
            image = Image.open(io.BytesIO(shape.image.blob))
            width, height = image.size
            crop = [shape.crop_left, shape.crop_top, shape.crop_right, shape.crop_bottom]
            if image.format == "GIF" and not any(crop):
                name = new_id() + ".gif"
                with open(os.path.join(self.folder, name), "wb") as file:
                    file.write(shape.image.blob)
            else:
                if any(value > 0 for value in crop):
                    image = image.crop((round(width * max(0, crop[0])), round(height * max(0, crop[1])), round(width * (1 - max(0, crop[2]))), round(height * (1 - max(0, crop[3])))))
                name = save_picture(image, self.folder)
            return [dict(box, id=new_id(), type="image", src=name, fit="contain")]
        except Exception:
            self.skipped += 1
            return []

    def video_element(self, shape, box, slide):
        """Vidéo ou son inséré dans le PowerPoint."""
        node = shape._element.find(".//" + P14 + "media")
        link = node.get(R + "embed") if node is not None else None
        try:
            part = slide.part.related_part(link)
            extension = part.partname.rsplit(".", 1)[-1].lower()
            sound = MEDIA_TYPES.get(extension, "").startswith("audio/")
            if extension not in MEDIA_TYPES:
                raise ValueError
            name = new_id() + "." + extension
            with open(os.path.join(self.folder, name), "wb") as file:
                file.write(part.blob)
            element = dict(box, id=new_id(), type="audio" if sound else "video", src=name, title=shape.name or "")
            if sound:
                element.update(w=max(box["w"], 520), h=130)
            else:
                try:
                    element["poster"] = save_picture(Image.open(io.BytesIO(shape.poster_frame.blob if hasattr(shape, "poster_frame") and shape.poster_frame else shape.image.blob)), self.folder)
                except Exception:
                    element["poster"] = None
            return [element]
        except Exception:
            self.skipped += 1
            return []

    def table_element(self, shape, box):
        table = shape.table
        cells = [["<br>".join(html_escape(p.text) for p in cell.text_frame.paragraphs) for cell in row.cells] for row in table.rows]
        sizes = [run.font.size.pt for row in table.rows for cell in row.cells for p in cell.text_frame.paragraphs for run in p.runs if run.font.size]
        size = round((sizes[0] if sizes else 18) * 12700 * self.scale)
        widths = [column.width for column in table.columns]
        return [dict(box, id=new_id(), type="table", cells=cells, cols=[width / max(widths) for width in widths], head=bool(table.first_row), rtl=table._tbl.tblPr is not None and table._tbl.tblPr.get("rtl") in ("1", "true"), size=size, style="lignes")]

    def chart_element(self, shape, box):
        """Un graphique devient un tableau de ses valeurs."""
        try:
            plot = shape.chart.plots[0]
            series = list(plot.series)
            cells = [[""] + [html_escape(str(one.name or "")) for one in series]]
            for index, category in enumerate(plot.categories):
                cells.append([html_escape(str(category))] + [("%g" % one.values[index]).replace(".", ",") if one.values[index] is not None else "" for one in series])
            return [dict(box, id=new_id(), type="table", cells=cells[:40], cols=[1] * len(cells[0]), head=True, side=True, size=28)]
        except Exception:
            self.skipped += 1
            return []

    def read_shapes(self, shapes, slide, theme, dark, frame=(1, 1, 0, 0)):
        elements = []
        for shape in shapes:
            if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
                transform = shape._element.find(P + "grpSpPr/" + A + "xfrm")
                inner = [transform.find(A + name) for name in ("off", "ext", "chOff", "chExt")] if transform is not None else [None]
                if any(node is None for node in inner):
                    continue
                off_x, off_y = int(inner[0].get("x")), int(inner[0].get("y"))
                ratio_x = int(inner[1].get("cx")) / max(1, int(inner[3].get("cx")))
                ratio_y = int(inner[1].get("cy")) / max(1, int(inner[3].get("cy")))
                move_x, move_y = off_x - int(inner[2].get("x")) * ratio_x, off_y - int(inner[2].get("y")) * ratio_y
                child = (frame[0] * ratio_x, frame[1] * ratio_y, move_x * frame[0] + frame[2], move_y * frame[1] + frame[3])
                elements += self.read_shapes(shape.shapes, slide, theme, dark, child)
                continue
            box = self.place(shape, frame)
            tag = shape._element.tag
            if shape._element.find(".//" + P14 + "media") is not None:
                elements += self.video_element(shape, box, slide)
            elif tag == P + "pic":
                elements += self.picture_element(shape, box)
            elif tag == P + "cxnSp":
                elements += self.line_element(shape, box, theme)
            elif getattr(shape, "has_table", False) and shape.has_table:
                elements += self.table_element(shape, box)
            elif getattr(shape, "has_chart", False) and shape.has_chart:
                elements += self.chart_element(shape, box)
            elif tag == P + "sp":
                back = self.shape_element(shape, box, theme)
                elements += back
                inside = readable_on(back[0]["fill"]) if back and back[0]["fill"] else dark
                letters = shape._element.find(P + "style/" + A + "fontRef")
                if letters is not None and len(letters):
                    wrapper = etree.Element(A + "solidFill")
                    wrapper.append(copy.deepcopy(letters[0]))
                    inside = self.color(wrapper, theme) or inside
                if shape.has_text_frame:
                    elements += self.text_elements(shape, box, slide, theme, inside)
            else:
                self.skipped += 1
        return elements

    def notes(self, slide):
        return slide.notes_slide.notes_text_frame.text.strip() if slide.has_notes_slide and slide.notes_slide.notes_text_frame else ""

    def infos(self):
        """Pour la version fidèle : titre, notes, slide masquée et vidéos."""
        result = []
        for slide in self.deck.slides:
            videos = [shape for shape in slide.shapes if shape._element.find(".//" + P14 + "media") is not None]
            result.append({
                "label": (slide.shapes.title.text_frame.text.replace("\x0b", " ").strip()[:80] if slide.shapes.title is not None else ""),
                "notes": self.notes(slide), "off": slide._element.get("show") in ("0", "false"),
                "videos": lambda videos=videos, slide=slide: [item for shape in videos for item in self.video_element(shape, self.place(shape, (1, 1, 0, 0)), slide)],
            })
        return result

    def read(self, job):
        slides = []
        job.total = len(self.deck.slides)
        for index, slide in enumerate(self.deck.slides):
            theme = self.theme(slide)
            color, picture = self.background(slide, theme)
            elements = self.read_shapes(slide.shapes, slide, theme, readable_on(color))
            slides.append(slide_data(elements, bg=color, img=picture, notes=self.notes(slide), off=slide._element.get("show") in ("0", "false")))
            job.done = index + 1
        return {"slides": slides, "skipped": self.skipped}


def plain_text(html):
    return re.sub(r"<[^>]+>", "", html)


def readable_on(color):
    red, green, blue = (int(color[i:i + 2], 16) for i in (1, 3, 5))
    return "#18201D" if red * .299 + green * .587 + blue * .114 > 140 else "#FFFFFF"


# ---------- Word : chaque titre ouvre une slide

def word_html(paragraph):
    html = ""
    for run in paragraph.runs:
        part = html_escape(run.text).replace("\n", "<br>")
        for on, tag in ((run.bold, "b"), (run.italic, "i"), (run.underline, "u"), (run.font.superscript, "sup"), (run.font.subscript, "sub")):
            part = "<%s>%s</%s>" % (tag, part, tag) if on and part.strip() else part
        html += part
    return (html or html_escape(paragraph.text)).strip()


def import_word(path, folder, job):
    try:
        document = docx.Document(path)
    except Exception:
        raise Problem("Ce fichier Word n'est pas lisible. Enregistrez-le au format .docx.")
    slides = []
    state = {"title": "", "items": []}
    more = {"ar": " (تابع)", "en": " (continued)"}.get(read_settings().get("lang"), " (suite)")
    skipped = 0

    def heading(html, more=""):
        return {"id": new_id(), "type": "text", "font": "titre", "size": 76, "x": 130, "y": 96, "w": 1660, "h": 90, "html": html + more, "ph": "Titre de la slide"}

    def flush():
        """Répartit les points en plusieurs slides quand il y en a trop."""
        items, state["items"] = state["items"], []
        packs, size = [[]], 0
        for item in items:
            weight = 1 + len(plain_text(item["html"])) // 68
            if packs[-1] and size + weight > 8:
                packs.append([])
                size = 0
            packs[-1].append(item)
            size += weight
        if not items and not state["title"]:
            return
        if not items and slides and slides[-1].get("title") == state["title"]:
            return
        for index, pack in enumerate(packs):
            elements = [heading(state["title"], more if index else "")] if state["title"] else []
            if pack:
                elements.append({"id": new_id(), "type": "list", "x": 130, "y": 290 if state["title"] else 130, "w": 1660, "size": 44, "gap": 24, "items": pack})
            slides.append(slide_data(elements, title=state["title"]))

    def picture_slides(paragraph):
        count = 0
        for blip in paragraph._p.iter(A + "blip"):
            try:
                image = Image.open(io.BytesIO(document.part.related_parts[blip.get(R + "embed")].blob))
                name = save_picture(image, folder)
                scale = min(1660 / image.width, (740 if state["title"] else 940) / image.height)
                w, h = round(image.width * scale), round(image.height * scale)
                top = 280 if state["title"] else 70
                if state["items"]:
                    flush()
                elements = [heading(state["title"])] if state["title"] else []
                elements.append({"id": new_id(), "type": "image", "src": name, "x": (SLIDE_W - w) // 2, "y": top, "w": w, "h": h, "fit": "contain"})
                slides.append(slide_data(elements, title=state["title"]))
            except Exception:
                count += 1
        return count

    blocks = list(document.iter_inner_content())
    job.total = len(blocks)
    for index, block in enumerate(blocks):
        job.done = index + 1
        if isinstance(block, docx.table.Table):
            if state["items"]:
                flush()
            cells = [["<br>".join(word_html(p) for p in cell.paragraphs) for cell in row.cells] for row in block.rows]
            if cells:
                size = 24 if len(cells) > 10 else 32 if len(cells) > 6 else 38
                elements = [heading(state["title"])] if state["title"] else []
                elements.append({"id": new_id(), "type": "table", "cells": cells[:40], "cols": [1] * len(cells[0]), "head": True, "rtl": block._tbl.tblPr.find(W + "bidiVisual") is not None, "x": 130, "y": 280 if state["title"] else 100, "w": 1660, "size": size})
                slides.append(slide_data(elements, title=state["title"]))
            continue
        skipped += picture_slides(block)
        html = word_html(block)
        style = block.style.name if block.style is not None else ""
        if not html:
            continue
        if style == "Title" and not slides and not state["items"]:
            slides.append(slide_data([
                {"id": new_id(), "type": "text", "font": "titre", "size": 130, "x": 130, "y": 360, "w": 1660, "h": 150, "html": html},
                {"id": new_id(), "type": "text", "size": 52, "color": "soft", "x": 130, "y": 600, "w": 1660, "h": 70, "html": "", "ph": "Sous-titre, date ou nom"}]))
        elif re.match(r"^Heading [1-3]$", style):
            flush()
            state["title"] = html
        else:
            level = 0
            numbering = block._p.pPr.numPr if block._p.pPr is not None else None
            if numbering is not None and numbering.ilvl is not None:
                level = min(2, int(numbering.ilvl.val))
            found = re.match(r"^List .*?(\d)$", style)
            state["items"].append({"html": html, "lvl": min(2, int(found.group(1)) - 1) if found else level})
    flush()
    for slide in slides:
        slide.pop("title", None)
    if not slides:
        raise Problem("Ce document Word est vide.")
    return {"slides": slides, "skipped": skipped}


# ---------- Travaux longs, avec progression

class Job:
    def __init__(self):
        self.done = self.total = 0
        self.step = ""
        self.result = self.error = None
        self.over = False


jobs = {}


def start_job(work):
    job = Job()
    key = secrets.token_hex(8)
    jobs[key] = job

    def run():
        try:
            job.result = work(job)
        except Problem as error:
            job.error = str(error)
        except Exception as error:
            job.error = "%s : %s" % (type(error).__name__, error)
        job.over = True

    threading.Thread(target=run, daemon=True).start()
    return key


def api_job(data):
    job = jobs.get(data.get("id"))
    if not job:
        raise Problem("Travail introuvable.")
    if job.over:
        jobs.pop(data["id"], None)
    if job.error:
        raise Problem(job.error)
    return {"done": job.done, "total": job.total, "step": job.step, "over": job.over, "result": job.result}


def convert(path, extension, mode, course_id):
    folder = media_dir(course_id)
    os.makedirs(folder, exist_ok=True)

    def work(job):
        try:
            if extension == "pdf":
                return import_pdf(path, folder, job)
            if extension == "docx":
                return import_word(path, folder, job)
            if extension in OFFICE_TYPES:
                if mode == "fidele" or extension in ("ppt", "pps", "odp"):
                    return import_office_pictures(path, folder, job)
                return PowerPointReader(path, folder).read(job)
            raise Problem("Ce format ne peut pas être importé : ." + extension[:8])
        finally:
            try:
                os.remove(path)
            except OSError:
                pass

    return start_job(work)


def api_converters(data):
    return {"faithful": "PowerPoint" if has_powerpoint() else "LibreOffice" if find_libreoffice() else None}


# ---------------------------------------------------------------- WebSocket (bibliothèque standard)

class Channel:
    """Connexion WebSocket : envois par une file séparée, pour qu'un téléphone endormi ne bloque jamais le PC."""

    def __init__(self, handler):
        self.sock = handler.connection
        self.reader = handler.rfile
        self.queue = queue.Queue(maxsize=400)
        self.alive = True
        accept = base64.b64encode(hashlib.sha1(
            (handler.headers.get("Sec-WebSocket-Key", "") + "258EAFA5-E914-47DA-95CA-C5AB0DC85B11").encode()
        ).digest()).decode()
        self.sock.sendall((
            "HTTP/1.1 101 Switching Protocols\r\nUpgrade: websocket\r\nConnection: Upgrade\r\n"
            "Sec-WebSocket-Accept: " + accept + "\r\n\r\n").encode())
        try:
            self.sock.setsockopt(socket.IPPROTO_TCP, socket.TCP_NODELAY, 1)
        except OSError:
            pass
        self.sock.settimeout(25)
        threading.Thread(target=self._write, daemon=True).start()

    def _frame(self, code, payload):
        size = len(payload)
        if size < 126:
            head = struct.pack("!BB", 0x80 | code, size)
        elif size < 65536:
            head = struct.pack("!BBH", 0x80 | code, 126, size)
        else:
            head = struct.pack("!BBQ", 0x80 | code, 127, size)
        return head + payload

    def _write(self):
        while self.alive:
            item = self.queue.get()
            if item is None:
                break
            try:
                self.sock.sendall(self._frame(*item))
            except OSError:
                break
        self._shut()

    def _shut(self):
        self.alive = False
        try:
            self.sock.shutdown(socket.SHUT_RDWR)
        except OSError:
            pass

    def _put(self, item):
        try:
            self.queue.put_nowait(item)
        except queue.Full:
            self._shut()

    def send(self, message):
        if self.alive:
            text = message if isinstance(message, str) else json.dumps(message, ensure_ascii=False)
            self._put((1, text.encode("utf-8")))

    def close(self, code=1000):
        self._put((8, struct.pack("!H", code)))
        self._put(None)

    def _exact(self, size):
        data = self.reader.read(size)
        if data is None or len(data) < size:
            raise ConnectionError
        return data

    def messages(self, limit):
        parts = []
        total = 0
        try:
            while self.alive:
                first, second = self._exact(2)
                code, size = first & 15, second & 127
                if size == 126:
                    size = struct.unpack("!H", self._exact(2))[0]
                elif size == 127:
                    size = struct.unpack("!Q", self._exact(8))[0]
                total += size
                if total > limit or not second & 128:
                    break
                mask = self._exact(4)
                data = self._exact(size)
                if size:
                    long_mask = (mask * (size // 4 + 1))[:size]
                    data = (int.from_bytes(data, "big") ^ int.from_bytes(long_mask, "big")).to_bytes(size, "big")
                if code == 8:
                    break
                if code == 9:
                    self._put((10, data))
                    total = 0
                    continue
                if code == 10:
                    total = 0
                    continue
                parts.append(data)
                if first & 128:
                    yield b"".join(parts).decode("utf-8", "replace")
                    parts, total = [], 0
        except (OSError, ConnectionError, ValueError):
            pass
        finally:
            self._put(None)
            self._shut()


# ---------------------------------------------------------------- Séance : un seul PC, un seul téléphone

class Session:
    def __init__(self):
        self.lock = threading.RLock()
        self.pc = None
        self.phone = None
        self.token = None      # dans le QR code, détruit au premier usage
        self.secret = None     # donné au téléphone qui a utilisé le QR code
        self.course = None
        self.shared = None     # PDF proposé aux étudiants par le réseau local

    def _drop_phone(self, code):
        phone, self.phone = self.phone, None
        if phone:
            phone.close(code)

    def start(self, course_id):
        with self.lock:
            self._drop_phone(4000)
            self.course = course_id
            self.secret = None
            self.token = secrets.token_urlsafe(18)

    def renew(self):
        """Nouveau QR code : l'ancien téléphone perd la main immédiatement."""
        with self.lock:
            if not self.course:
                raise Problem("Aucune présentation en cours.")
            self._drop_phone(4001)
            self.secret = None
            self.token = secrets.token_urlsafe(18)

    def stop(self):
        with self.lock:
            self._drop_phone(4000)
            self.course = self.token = self.secret = self.shared = None

    def claim(self, token):
        with self.lock:
            if not self.token or not hmac.compare_digest(self.token.encode(), str(token).encode()):
                return None
            self.token = None
            self.secret = secrets.token_urlsafe(32)
            secret = self.secret
        self.to_pc({"ev": "claimed"})
        return secret

    def allowed(self, secret):
        with self.lock:
            return bool(self.secret and secret and hmac.compare_digest(self.secret.encode(), str(secret).encode()))

    def to_pc(self, message):
        pc = self.pc
        if pc:
            pc.send(message)

    def to_phone(self, message):
        phone = self.phone
        if phone:
            phone.send(message)

    def join_phone(self, channel, secret):
        with self.lock:
            if not self.allowed(secret):
                return False
            old, self.phone = self.phone, channel
        if old:
            old.close(4002)
        self.to_pc({"ev": "phone", "on": True})
        return True

    def leave_phone(self, channel):
        with self.lock:
            if self.phone is not channel:
                return
            self.phone = None
        self.to_pc({"ev": "phone", "on": False})


session = Session()


# ---------------------------------------------------------------- Réseau de la salle

def lan_addresses():
    found = []

    def add(address):
        if address and address not in found and not address.startswith(("127.", "169.254.", "0.")):
            found.append(address)

    for target in ("8.8.8.8", "10.255.255.254"):
        probe = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
        try:
            probe.connect((target, 9))
            add(probe.getsockname()[0])
        except OSError:
            pass
        finally:
            probe.close()
    try:
        for info in socket.getaddrinfo(socket.gethostname(), None, socket.AF_INET):
            add(info[4][0])
    except OSError:
        pass
    # Le point d'accès du PC est toujours un choix volontaire : il passe en premier
    found.sort(key=lambda address: 0 if address.startswith("192.168.137.") else 1)
    return found


# ---------------------------------------------------------------- Réglages du PC

SETTINGS_FILE = os.path.join(DATA, "reglages.json")


def read_settings():
    try:
        with open(SETTINGS_FILE, encoding="utf-8") as file:
            saved = json.load(file)
            return saved if isinstance(saved, dict) else {}
    except (OSError, ValueError):
        return {}


def relay_url():
    return read_settings().get("relay") or RELAY


def api_settings(data):
    return {"lang": read_settings().get("lang"), "relay": read_settings().get("relay"), "original": RELAY}


def api_settings_save(data):
    saved = read_settings()
    if data.get("lang") in ("fr", "ar", "en"):
        saved["lang"] = data["lang"]
    if "relay" in data:
        address = str(data["relay"] or "").strip().rstrip("/")
        if address and not re.match(r"^(https://[A-Za-z0-9.-]+\.[A-Za-z]{2,}|http://127\.0\.0\.1)(:\d+)?$", address):
            raise Problem("L'adresse doit ressembler à https://nom.compte.workers.dev")
        # Une adresse vide, ou celle d'origine, remet le réglage par défaut
        saved["relay"] = address if address != RELAY else ""
    with open(SETTINGS_FILE + ".tmp", "w", encoding="utf-8") as file:
        json.dump(saved, file, ensure_ascii=False)
    os.replace(SETTINGS_FILE + ".tmp", SETTINGS_FILE)
    return api_settings({})


def api_relay_test(data):
    answer = relay("/")
    return {"votes": bool(answer.get("votes")), "files": bool(answer.get("files"))} if answer and answer.get("app") == "magistra-etudiants" else None


def qr_code(url):
    return segno.make(url, error="m", micro=False).svg_inline(scale=8, border=2, dark="#0F2620", light="#FFFFFF", omitsize=True)


def invitation(address=None):
    addresses = lan_addresses()
    chosen = address if address in addresses else (addresses[0] if addresses else None)
    result = {"ips": addresses, "ip": chosen, "port": servers["room"], "svg": None, "url": None}
    if chosen and session.token:
        url = "http://%s:%d/r/%s" % (chosen, servers["room"], session.token)
        result["url"] = url
        result["svg"] = qr_code(url)
    return result


# ---------------------------------------------------------------- Fenêtre Windows

window = None
fullscreen = False


def user32():
    # Instance privée : ne modifie pas les fonctions partagées avec pywebview
    from ctypes import wintypes
    library = ctypes.WinDLL("user32", use_last_error=True)
    library.SetWindowPos.argtypes = [wintypes.HWND, wintypes.HWND, ctypes.c_int, ctypes.c_int, ctypes.c_int, ctypes.c_int, wintypes.UINT]
    library.SetWindowPos.restype = wintypes.BOOL
    for name in ("IsIconic", "SetForegroundWindow"):
        getattr(library, name).argtypes = [wintypes.HWND]
    library.ShowWindow.argtypes = [wintypes.HWND, ctypes.c_int]
    return library


def monitors():
    if not WINDOWS:
        return []
    from ctypes import wintypes
    rects = []
    callback_type = ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HMONITOR, wintypes.HDC, ctypes.POINTER(wintypes.RECT), wintypes.LPARAM)

    def each(handle, context, rect, data):
        area = rect.contents
        rects.append((area.left, area.top, area.right - area.left, area.bottom - area.top))
        return True

    callback = callback_type(each)
    library = user32()
    library.EnumDisplayMonitors.argtypes = [wintypes.HDC, ctypes.POINTER(wintypes.RECT), callback_type, wintypes.LPARAM]
    library.EnumDisplayMonitors(None, None, callback, 0)
    return rects


def bring_to_front():
    if window is None or not WINDOWS:
        return
    library = user32()
    handle = window.native.Handle.ToInt64()
    if library.IsIconic(handle):
        library.ShowWindow(handle, 9)
    library.SetForegroundWindow(handle)


def set_fullscreen(wanted):
    global fullscreen
    if window is None or wanted == fullscreen:
        return
    if wanted:
        window.restore()
    window.toggle_fullscreen()
    fullscreen = wanted
    if not wanted:
        window.maximize()


def move_to_screen(index):
    rects = monitors()
    if window is None or not 0 <= index < len(rects):
        raise Problem("Écran introuvable.")
    was_full = fullscreen
    set_fullscreen(False)
    window.restore()
    left, top, width, height = rects[index]
    handle = window.native.Handle.ToInt64()
    user32().SetWindowPos(handle, None, left + width // 10, top + height // 10, width * 8 // 10, height * 8 // 10, 0x0014)
    time.sleep(0.15)
    if was_full:
        set_fullscreen(True)
    else:
        window.maximize()


def open_firewall():
    if not WINDOWS:
        raise Problem("Disponible seulement sous Windows.")
    command = 'advfirewall firewall add rule name="%s" dir=in action=allow program="%s" enable=yes profile=any' % (APP, sys.executable)
    # Windows affiche sa propre demande de confirmation (droits administrateur)
    if ctypes.windll.shell32.ShellExecuteW(None, "runas", "netsh", command, None, 0) <= 32:
        raise Problem("Autorisation refusée. Il faut accepter la demande de Windows.")


def save_path(filename, kind="Cours Magistra (*.magistra)", extension=".magistra"):
    if window is None:
        raise Problem("La fenêtre n'est pas prête.")
    dialog = getattr(webview, "FileDialog", None)
    mode = dialog.SAVE if dialog else webview.SAVE_DIALOG
    chosen = window.create_file_dialog(mode, save_filename=filename, file_types=(kind,))
    if not chosen:
        return None
    path = chosen if isinstance(chosen, str) else chosen[0]
    return path if path.lower().endswith(extension) else path + extension


# ---------------------------------------------------------------- Internet : Worker des étudiants, YouTube

def fetch_url(url, data=None, headers=None, seconds=8):
    """Appel internet, avec le proxy de Windows s'il y en a un."""
    request = urllib.request.Request(url, data=data, headers=dict({"User-Agent": "Mozilla/5.0 Magistra"}, **(headers or {})))
    with urllib.request.urlopen(request, timeout=seconds) as answer:
        return answer.read()


def relay(path, data=None, headers=None, seconds=8):
    """Appel au Worker « magistra-etudiants ». Renvoie None s'il est injoignable."""
    if isinstance(data, dict):
        data = json.dumps(data).encode("utf-8")
        headers = dict({"Content-Type": "application/json"}, **(headers or {}))
    try:
        return json.loads(fetch_url(relay_url() + path, data, headers, seconds).decode("utf-8"))
    except (OSError, ValueError):
        return None


def api_youtube(data):
    found = re.search(r"(?:youtu\.be/|[?&]v=|/embed/|/shorts/|/live/)([\w-]{11})", str(data.get("url") or ""))
    if not found:
        raise Problem("Ce lien YouTube n'est pas reconnu.")
    video = found.group(1)
    result = {"yt": video, "title": "Vidéo YouTube", "poster": None}
    try:
        page = quote("https://www.youtube.com/watch?v=" + video, safe="")
        info = json.loads(fetch_url("https://www.youtube.com/oembed?format=json&url=" + page).decode("utf-8"))
        result["title"] = str(info.get("title") or result["title"])[:90]
    except urllib.error.HTTPError as error:
        if error.code in (401, 403):
            raise Problem("Le propriétaire de cette vidéo interdit de la lire ailleurs que sur YouTube.")
        if error.code in (400, 404):
            raise Problem("Cette vidéo YouTube n'existe pas ou elle est privée.")
    except (OSError, ValueError):
        raise Problem("Internet est nécessaire pour ajouter une vidéo YouTube.")
    folder = media_dir(data.get("course"))
    os.makedirs(folder, exist_ok=True)
    for size in ("maxresdefault", "hqdefault"):
        try:
            image = Image.open(io.BytesIO(fetch_url("https://i.ytimg.com/vi/%s/%s.jpg" % (video, size))))
            result["poster"] = save_picture(image, folder)
            break
        except Exception:
            continue
    return result


# ---------------------------------------------------------------- Vote des étudiants

class Vote:
    """Par internet si possible (les étudiants utilisent leur 4G), sinon par le réseau du PC."""

    def __init__(self):
        self.lock = threading.RLock()
        self.reset()

    def reset(self):
        with self.lock:
            self.mode = None
            self.base = relay_url()
            self.code = self.secret = None
            self.n = 0
            self.open = False
            self.question = ""
            self.options = []
            self.votes = {}

    def start(self, question, options):
        with self.lock:
            answer = None
            if self.mode != "local":
                answer = relay("/api/open", {"question": question, "options": options, "code": self.code, "secret": self.secret})
            if answer and answer.get("code"):
                self.mode, self.code, self.secret, self.n = "internet", answer["code"], answer["secret"], answer["n"]
            else:
                if self.mode != "local":
                    self.mode, self.code, self.n = "local", "".join(secrets.choice("ABCDEFGHJKMNPQRSTUVWXYZ23456789") for _ in range(5)), 0
                self.n += 1
            self.question, self.options, self.votes, self.open = question, options, {}, True
            number = self.n
        if self.mode == "internet":
            threading.Thread(target=self.watch, args=(number,), daemon=True).start()
        return self.link()

    def link(self):
        address = lan_addresses()
        if self.mode == "internet":
            url = self.base + "/s/" + self.code
        elif address:
            url = "http://%s:%d/s/%s" % (address[0], servers["room"], self.code)
        else:
            raise Problem("Ce PC n'est relié à aucun réseau : le vote ne peut pas commencer.")
        return {"mode": self.mode, "url": url, "svg": qr_code(url), "n": self.n}

    def watch(self, number):
        """Suit les réponses arrivées par internet."""
        last = None
        while self.open and self.n == number:
            answer = relay("/api/results?code=" + self.code, headers={"X-Secret": self.secret})
            if answer and answer.get("n") == number and answer != last and self.open:
                last = answer
                self.tell(answer["counts"])
            time.sleep(1.5)

    def counts(self):
        totals = [0] * len(self.options)
        for choice in self.votes.values():
            totals[choice] += 1
        return totals

    def tell(self, counts):
        session.to_pc({"ev": "votes", "n": self.n, "counts": counts, "total": sum(counts)})

    def stop(self):
        with self.lock:
            self.open = False
            if self.mode == "internet":
                answer = relay("/api/close", {"code": self.code, "secret": self.secret})
                return {"n": self.n, "counts": answer["counts"], "total": answer["total"]} if answer and "counts" in answer else None
            counts = self.counts()
            return {"n": self.n, "counts": counts, "total": sum(counts)}

    # Réseau local : mêmes réponses que le Worker
    def local_poll(self, code):
        with self.lock:
            if self.mode != "local" or code != self.code:
                return None
            return {"n": self.n, "question": self.question, "options": self.options, "open": self.open}

    def local_vote(self, data):
        with self.lock:
            if self.mode != "local" or data.get("code") != self.code:
                return 404
            if not self.open or data.get("n") != self.n:
                return 409
            voter, choice = str(data.get("voter") or ""), data.get("choice")
            if not re.match(r"^[a-f0-9]{16,64}$", voter) or not isinstance(choice, int) or not 0 <= choice < len(self.options) or len(self.votes) > 5000:
                return 400
            self.votes[voter] = choice
            counts = self.counts()
        self.tell(counts)
        return 200


vote = Vote()


def api_vote_open(data):
    options = [str(option)[:200] for option in data.get("options") or []][:6]
    if len(options) < 2:
        raise Problem("Il faut au moins deux réponses.")
    return vote.start(str(data.get("question") or "")[:500], options)


def api_vote_close(data):
    return vote.stop()


# ---------------------------------------------------------------- PDF : le moteur de Edge imprime les slides

BROWSER_FLAGS = ["--headless", "--disable-gpu", "--no-first-run", "--no-default-browser-check", "--disable-extensions", "--no-pdf-header-footer", "--print-to-pdf-no-header"]
prints = {}


def find_browser():
    return find_program(
        r"Microsoft\Edge\Application\msedge.exe", r"Google\Chrome\Application\chrome.exe", r"Google\Chrome\Application\google-chrome.exe",
        r"BraveSoftware\Brave-Browser\Application\brave.exe",
    )


def make_pdf(course, ink, target):
    browser = find_browser()
    if not browser:
        raise Problem("Microsoft Edge ou Google Chrome est nécessaire pour créer le PDF.")
    key = secrets.token_urlsafe(16)
    prints[key] = {"role": "print", "course": course, "ink": ink or {}}
    try:
        with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as profile:
            address = "http://127.0.0.1:%d/print?job=%s" % (servers["local"], key)
            hidden_run([browser, *BROWSER_FLAGS, "--user-data-dir=" + profile, "--print-to-pdf=" + target, address], 300)
    except subprocess.TimeoutExpired:
        raise Problem("La création du PDF a pris trop de temps.")
    except OSError:
        raise Problem("Le PDF n'a pas pu être créé.")
    finally:
        prints.pop(key, None)
    if not os.path.isfile(target) or os.path.getsize(target) < 500:
        raise Problem("Le PDF n'a pas pu être créé.")


def file_title(title):
    return re.sub(r'[\\/:*?"<>|\r\n\t]+', " ", str(title or "Cours")).strip()[:80] or "Cours"


def api_pdf(data):
    course = read_course(data.get("id"))
    path = save_path(file_title(course.get("title")) + ".pdf", "PDF (*.pdf)", ".pdf")
    if not path:
        return None

    def work(job):
        make_pdf(course, data.get("ink"), path)
        return path

    return start_job(work)


def api_share(data):
    """À la fin du cours : les étudiants scannent un QR code et reçoivent le PDF."""
    course = read_course(session.course)

    def work(job):
        job.step = "Création du PDF…"
        path = os.path.join(DATA, "partage.pdf")
        make_pdf(course, data.get("ink"), path)
        title = file_title(course.get("title"))
        if os.path.getsize(path) <= 25 * 1024 * 1024:
            job.step = "Envoi du PDF…"
            with open(path, "rb") as file:
                answer = relay("/api/file", file.read(), {"Content-Type": "application/pdf", "X-Name": quote(title)}, 180)
            if answer and answer.get("code"):
                url = relay_url() + "/f/" + answer["code"]
                return {"mode": "internet", "url": url, "svg": qr_code(url)}
        addresses = lan_addresses()
        if not addresses:
            raise Problem("Ce PC n'est relié à aucun réseau : le PDF ne peut pas être partagé.")
        session.shared = {"code": secrets.token_hex(4), "path": path, "title": title}
        url = "http://%s:%d/f/%s" % (addresses[0], servers["room"], session.shared["code"])
        return {"mode": "local", "url": url, "svg": qr_code(url)}

    return start_job(work)


# ---------------------------------------------------------------- Séances : bilan du temps et voix

SEANCE = re.compile(r"^\d{10,14}$")
VOICE = re.compile(r"^voix-\d{3}\.(webm|m4a)$")


def seance_dir(course_id, seance):
    if not SEANCE.match(str(seance or "")):
        raise Problem("Séance inconnue.")
    return os.path.join(course_dir(course_id), "seances", str(seance))


def read_seance(course_id, seance):
    try:
        with open(os.path.join(seance_dir(course_id, seance), "bilan.json"), encoding="utf-8") as file:
            return json.load(file)
    except (OSError, ValueError):
        raise Problem("Cette séance est illisible.")


def api_seance_save(data):
    folder = seance_dir(data.get("course"), data.get("seance"))
    if not os.path.isdir(course_dir(data.get("course"))):
        raise Problem("Cours inconnu.")
    os.makedirs(folder, exist_ok=True)
    path = os.path.join(folder, "bilan.json")
    with open(path + ".tmp", "w", encoding="utf-8") as file:
        json.dump(data.get("report") or {}, file, ensure_ascii=False)
    os.replace(path + ".tmp", path)


def api_seances(data):
    root = os.path.join(course_dir(data.get("id")), "seances")
    result = []
    for name in sorted(os.listdir(root), reverse=True) if os.path.isdir(root) else []:
        try:
            report = read_seance(data["id"], name)
        except Problem:
            continue
        files = {item for item in os.listdir(os.path.join(root, name)) if VOICE.match(item)}
        report["voice"] = [item for item in report.get("voice") or [] if item.get("file") in files]
        result.append(dict(report, seance=name))
    return result


def api_seance_delete(data):
    shutil.rmtree(seance_dir(data.get("course"), data.get("seance")), ignore_errors=True)


def api_voice_export(data):
    course = read_course(data.get("course"))
    report = read_seance(data["course"], data.get("seance"))
    path = save_path(file_title(course.get("title")) + " - voix.zip", "Archive (*.zip)", ".zip")
    if not path:
        return None
    folder = seance_dir(data["course"], data["seance"])
    with zipfile.ZipFile(path, "w", zipfile.ZIP_STORED) as archive:
        for index, item in enumerate(report.get("voice") or []):
            source = os.path.join(folder, str(item.get("file")))
            if VOICE.match(str(item.get("file"))) and os.path.isfile(source):
                archive.write(source, "%02d - %s.%s" % (index + 1, file_title(item.get("title") or "Slide"), source.rsplit(".", 1)[1]))
    return path


# ---------------------------------------------------------------- Commandes de l'interface du PC

def api_open(data):
    course = read_course(data.get("id"))
    clean_media(course)
    return course


def api_save(data):
    write_course(data.get("course"))


def api_delete(data):
    folder = course_dir(data.get("id"))
    name = "%s-%d" % (data["id"], int(time.time()))
    with store_lock:
        shutil.move(folder, os.path.join(TRASH, name))
    return name


def api_restore(data):
    name = str(data.get("name") or "")
    course_id = name.rsplit("-", 1)[0]
    target = course_dir(course_id)
    source = os.path.join(TRASH, course_id + "-" + name.rsplit("-", 1)[-1])
    if not os.path.isdir(source) or os.path.exists(target):
        raise Problem("Restauration impossible.")
    shutil.move(source, target)


def api_duplicate(data):
    course = read_course(data.get("id"))
    new_id = secrets.token_hex(6)
    os.makedirs(course_dir(new_id), exist_ok=True)
    if os.path.isdir(media_dir(course["id"])):
        shutil.copytree(media_dir(course["id"]), media_dir(new_id), dirs_exist_ok=True)
    course.update(id=new_id, title=(course.get("title") or "") + " " + str(data.get("suffix") or "(copie)")[:20], updated=int(time.time() * 1000))
    write_course(course)
    return new_id


def api_export(data):
    path = save_path(file_title(data.get("title")) + ".magistra")
    if path:
        export_course(data.get("id"), path)
    return path


def api_first_run(data):
    """Vrai une seule fois : au tout premier lancement, l'interface ajoute le cours d'exemple."""
    flag = os.path.join(DATA, "exemple.txt")
    if os.path.exists(flag) or os.listdir(COURSES):
        return False
    with open(flag, "w", encoding="utf-8") as file:
        file.write("ok")
    return True


def api_live_start(data):
    read_course(data.get("id"))
    vote.reset()
    session.start(data["id"])
    return invitation()


def api_live_renew(data):
    session.renew()
    return invitation(data.get("ip"))


def api_live_net(data):
    return invitation(data.get("ip"))


def api_live_stop(data):
    vote.open = False
    vote.reset()
    session.stop()


def api_full(data):
    set_fullscreen(bool(data.get("on")))


def api_screens(data):
    return [{"w": rect[2], "h": rect[3]} for rect in monitors()]


def api_screen(data):
    move_to_screen(int(data.get("index", 0)))


def api_firewall(data):
    open_firewall()


def api_hotspot(data):
    if not WINDOWS:
        raise Problem("Disponible seulement sous Windows.")
    os.startfile("ms-settings:network-mobilehotspot")


API = {
    "courses": lambda data: list_courses(), "open": api_open, "save": api_save, "delete": api_delete,
    "restore": api_restore, "duplicate": api_duplicate, "export": api_export, "first-run": api_first_run,
    "live-start": api_live_start, "live-renew": api_live_renew, "live-net": api_live_net, "live-stop": api_live_stop,
    "settings": api_settings, "settings-save": api_settings_save, "relay-test": api_relay_test,
    "job": api_job, "converters": api_converters, "youtube": api_youtube, "pdf": api_pdf, "share": api_share,
    "vote-open": api_vote_open, "vote-close": api_vote_close,
    "seances": api_seances, "seance-save": api_seance_save, "seance-delete": api_seance_delete, "voice-export": api_voice_export,
    "full": api_full, "screens": api_screens, "screen": api_screen, "firewall": api_firewall, "hotspot": api_hotspot,
}


# ---------------------------------------------------------------- Serveurs

class Base(BaseHTTPRequestHandler):
    protocol_version = "HTTP/1.1"
    timeout = 60

    def log_message(self, *args):
        pass

    def reply(self, status, body, kind="text/plain; charset=utf-8", extra=None):
        if isinstance(body, str):
            body = body.encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", kind)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.send_header("X-Content-Type-Options", "nosniff")
        self.send_header("Referrer-Policy", "no-referrer")
        for name, value in (extra or {}).items():
            self.send_header(name, value)
        self.end_headers()
        if self.command != "HEAD":
            self.wfile.write(body)

    def reply_json(self, value, status=200):
        self.reply(status, json.dumps(value, ensure_ascii=False), "application/json; charset=utf-8")

    def page(self, boot):
        # « </ » est échappé : un titre de cours ne peut pas fermer la balise
        boot = dict(boot, lang=read_settings().get("lang"))
        script = "<script>window.MAGISTRA = " + json.dumps(boot).replace("</", "<\\/") + ";</script>"
        self.reply(200, HTML_PAGE.replace("<head>", "<head>" + script, 1), "text/html; charset=utf-8")

    def body(self, limit):
        size = int(self.headers.get("Content-Length") or 0)
        if size > limit:
            self.close_connection = True
            raise Problem("Envoi trop volumineux.")
        return self.rfile.read(size)

    def is_socket(self):
        return "websocket" in (self.headers.get("Upgrade") or "").lower()

    def media(self, course_id, name):
        """Envoie un média, morceau par morceau, avec avance rapide possible (Range)."""
        if not COURSE_ID.match(course_id or "") or not MEDIA_NAME.match(name):
            return self.reply(404, "Introuvable")
        self.send_path(os.path.join(media_dir(course_id), name))

    def send_path(self, path, extra=None):
        if not os.path.isfile(path):
            return self.reply(404, "Introuvable")
        name = os.path.basename(path)
        size = os.path.getsize(path)
        start, end, status = 0, size - 1, 200
        wanted = re.match(r"bytes=(\d*)-(\d*)$", self.headers.get("Range") or "")
        if wanted and size and (wanted.group(1) or wanted.group(2)):
            if wanted.group(1):
                start = int(wanted.group(1))
                end = min(int(wanted.group(2) or size - 1), size - 1)
            else:
                start = max(0, size - int(wanted.group(2)))
            if start > end:
                return self.reply(416, "", extra={"Content-Range": "bytes */%d" % size})
            status = 206
        kind = MEDIA_TYPES.get(name.rsplit(".", 1)[1]) or mimetypes.guess_type(name)[0] or "application/octet-stream"
        self.send_response(status)
        self.send_header("Content-Type", kind)
        self.send_header("Content-Length", str(end - start + 1))
        self.send_header("Accept-Ranges", "bytes")
        self.send_header("Cache-Control", "private, max-age=86400")
        self.send_header("X-Content-Type-Options", "nosniff")
        if not extra:
            self.send_header("Content-Security-Policy", "default-src 'none'; style-src 'unsafe-inline'; sandbox")
        for header, value in (extra or {}).items():
            self.send_header(header, value)
        if status == 206:
            self.send_header("Content-Range", "bytes %d-%d/%d" % (start, end, size))
        self.end_headers()
        if self.command == "HEAD":
            return
        try:
            with open(path, "rb") as file:
                file.seek(start)
                left = end - start + 1
                while left > 0:
                    chunk = file.read(min(262144, left))
                    if not chunk:
                        break
                    self.wfile.write(chunk)
                    left -= len(chunk)
        except OSError:
            self.close_connection = True


class LocalHandler(Base):
    """Interface du PC : accessible seulement depuis ce PC."""

    # Une vidéo en pause garde sa connexion ouverte : pas de délai limite ici
    timeout = None

    def trusted(self):
        host = (self.headers.get("Host") or "").split(":")[0]
        return host in ("127.0.0.1", "localhost")

    def do_GET(self):
        url = urlsplit(self.path)
        if not self.trusted():
            return self.reply(403, "Interdit")
        if url.path == "/":
            return self.page({"role": "pc", "key": KEY})
        if url.path == "/present":
            bring_to_front()
            return self.reply(200, APP)
        if url.path == "/print":
            work = prints.get((parse_qs(url.query).get("job") or [""])[0])
            return self.page(work) if work else self.reply(404, "Introuvable")
        parts = url.path.split("/")
        if len(parts) == 4 and parts[1] == "m":
            return self.media(parts[2], parts[3])
        if len(parts) == 5 and parts[1] == "seance" and COURSE_ID.match(parts[2]) and SEANCE.match(parts[3]) and VOICE.match(parts[4]):
            return self.send_path(os.path.join(seance_dir(parts[2], parts[3]), parts[4]))
        if url.path == "/ws" and self.is_socket():
            if not hmac.compare_digest((parse_qs(url.query).get("k") or [""])[0].encode(), KEY.encode()):
                return self.reply(403, "Interdit")
            self.close_connection = True
            channel = Channel(self)
            session.pc = channel
            if session.phone:
                channel.send({"ev": "phone", "on": True})
            for text in channel.messages(40_000_000):
                if text != "ping":
                    session.to_phone(text)
            if session.pc is channel:
                session.pc = None
            return None
        return self.reply(404, "Introuvable")

    def do_POST(self):
        url = urlsplit(self.path)
        if not self.trusted() or not hmac.compare_digest((self.headers.get("X-Key") or "").encode(), KEY.encode()):
            self.close_connection = True
            return self.reply(403, "Interdit")
        try:
            query = {name: values[0] for name, values in parse_qs(url.query).items()}
            if url.path == "/upload":
                value = self.upload(query)
            elif url.path == "/import":
                value = self.import_file()
            elif url.path == "/convert":
                value = self.convert_file(query)
            elif url.path == "/voice":
                value = self.save_voice(query)
            else:
                action = API.get(url.path[5:]) if url.path.startswith("/api/") else None
                data = json.loads(self.body(60_000_000).decode("utf-8") or "{}")
                if not action:
                    raise Problem("Commande inconnue.")
                value = action(data)
            return self.reply_json({"ok": True, "data": value})
        except Problem as error:
            return self.reply_json({"ok": False, "error": str(error)})
        except Exception as error:
            return self.reply_json({"ok": False, "error": "%s : %s" % (type(error).__name__, error)})

    def receive(self, path):
        left = int(self.headers.get("Content-Length") or 0)
        if shutil.disk_usage(DATA).free < left + 50_000_000:
            self.close_connection = True
            raise Problem("Il n'y a plus assez de place sur le disque.")
        try:
            with open(path, "wb") as file:
                while left > 0:
                    chunk = self.rfile.read(min(1_048_576, left))
                    if not chunk:
                        raise Problem("Envoi interrompu.")
                    file.write(chunk)
                    left -= len(chunk)
        except Exception:
            self.close_connection = True
            if os.path.exists(path):
                os.remove(path)
            raise

    def upload(self, query):
        extension = query.get("name", "").rsplit(".", 1)[-1].lower()
        if extension not in MEDIA_TYPES or extension == "pdf":
            self.close_connection = True
            raise Problem("Format non pris en charge : ." + extension[:8])
        folder = media_dir(query.get("course"))
        os.makedirs(folder, exist_ok=True)
        name = secrets.token_hex(6) + "." + extension
        self.receive(os.path.join(folder, name))
        return name

    def convert_file(self, query):
        extension = query.get("name", "").rsplit(".", 1)[-1].lower()
        if extension not in OFFICE_TYPES + ("pdf", "docx"):
            self.close_connection = True
            raise Problem("Ce format ne peut pas être importé : ." + extension[:8])
        media_dir(query.get("course"))
        path = os.path.join(DATA, "import-%s.%s" % (secrets.token_hex(4), extension))
        self.receive(path)
        return convert(path, extension, query.get("mode"), query["course"])

    def save_voice(self, query):
        """Ajoute un morceau de voix à la fin du fichier : une coupure ne fait perdre que quelques secondes."""
        name = str(query.get("file") or "")
        data = self.body(20_000_000)
        if not VOICE.match(name):
            raise Problem("Enregistrement invalide.")
        folder = seance_dir(query.get("course"), query.get("seance"))
        os.makedirs(folder, exist_ok=True)
        with open(os.path.join(folder, name), "ab") as file:
            file.write(data)

    def import_file(self):
        path = os.path.join(DATA, "import-%s.tmp" % secrets.token_hex(4))
        try:
            self.receive(path)
            return import_course(path)
        finally:
            if os.path.exists(path):
                os.remove(path)


class RoomHandler(Base):
    """Réseau de la salle : la page du téléphone, et pour les étudiants le vote et le PDF."""

    def do_GET(self):
        url = urlsplit(self.path)
        parts = url.path.split("/")
        if url.path == "/" or (len(parts) == 3 and parts[1] == "r"):
            return self.page({"role": "phone"})
        if len(parts) == 4 and parts[1] == "m" and session.allowed(unquote(parts[2])):
            return self.media(session.course, parts[3])
        if len(parts) == 3 and parts[1] == "s":
            return self.reply(200, STUDENT_PAGE, "text/html; charset=utf-8")
        if url.path == "/api/poll":
            poll = vote.local_poll((parse_qs(url.query).get("code") or [""])[0])
            return self.reply_json(poll) if poll else self.reply_json({"error": "Vote introuvable."}, 404)
        shared = session.shared
        if len(parts) == 3 and parts[1] == "f" and shared and hmac.compare_digest(shared["code"].encode(), parts[2].encode()):
            return self.send_path(shared["path"], {"Content-Disposition": "inline; filename=\"cours.pdf\"; filename*=UTF-8''" + quote(shared["title"] + ".pdf")})
        if url.path == "/ws" and self.is_socket():
            secret = (parse_qs(url.query).get("s") or [""])[0]
            self.close_connection = True
            channel = Channel(self)
            if not session.join_phone(channel, secret):
                channel.close(4003)
                time.sleep(0.3)
                return None
            for text in channel.messages(65536):
                if text == "ping":
                    channel.send('{"t":"pong"}')
                elif session.phone is channel:
                    try:
                        session.to_pc({"ev": "cmd", "m": json.loads(text)})
                    except ValueError:
                        continue
            session.leave_phone(channel)
            return None
        return self.reply(404, "Introuvable")

    def do_POST(self):
        path = urlsplit(self.path).path
        if path == "/api/vote":
            try:
                status = vote.local_vote(json.loads(self.body(2000).decode("utf-8")))
            except (Problem, ValueError, AttributeError):
                status = 400
            return self.reply_json({"ok": status == 200}, status)
        if path != "/claim":
            self.close_connection = True
            return self.reply(404, "Introuvable")
        try:
            token = json.loads(self.body(2000).decode("utf-8")).get("token")
        except (Problem, ValueError, AttributeError):
            token = None
        secret = session.claim(token) if token else None
        if not secret:
            return self.reply_json({"ok": False}, 410)
        return self.reply_json({"ok": True, "secret": secret})


class Server(ThreadingHTTPServer):
    daemon_threads = True
    block_on_close = False
    # Sous Windows, cette option laisserait deux programmes prendre le même port
    allow_reuse_address = not WINDOWS

    def handle_error(self, request, client_address):
        pass


servers = {"local": 0, "room": 0}


def start_server(host, port, handler):
    for candidate in list(range(port, port + 10)) + [0]:
        try:
            server = Server((host, candidate), handler)
        except OSError:
            continue
        threading.Thread(target=server.serve_forever, daemon=True).start()
        return server.server_address[1]
    raise Problem("Aucun port disponible.")


def start_servers():
    for folder in (COURSES, TRASH):
        os.makedirs(folder, exist_ok=True)
    clean_trash()
    servers["local"] = start_server("127.0.0.1", LOCAL_PORT, LocalHandler)
    # Ouvert dès le lancement : Windows demande l'autorisation réseau tout de suite, pas devant l'amphi
    servers["room"] = start_server("0.0.0.0", ROOM_PORT, RoomHandler)
    return servers


def already_open():
    """Si Magistra est déjà ouvert, ramène sa fenêtre au premier plan."""
    try:
        # Sans passer par le proxy éventuel de l'université
        direct = urllib.request.build_opener(urllib.request.ProxyHandler({}))
        with direct.open("http://127.0.0.1:%d/present" % LOCAL_PORT, timeout=0.6) as answer:
            return answer.read() == APP.encode()
    except (OSError, ValueError):
        return False


def main():
    global window
    if already_open():
        return
    start_servers()
    address = "http://127.0.0.1:%d/" % servers["local"]
    window = webview.create_window(
        APP, address, width=1280, height=800, min_size=(860, 560),
        maximized=True, text_select=True, background_color="#17362F",
    )
    webview.start(private_mode=False, storage_path=os.path.join(DATA, "navigateur"))


if __name__ == "__main__":
    main()