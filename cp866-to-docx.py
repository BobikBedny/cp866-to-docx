import re
import sys
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Mm, Pt

DICT_NAME = "словарь.txt"
FONT_NAME = "Times New Roman"
FONT_SIZE = 13

# Сокращения, после точки которых предложение практически всегда продолжается
NEVER_END = set("""
ул им тов гр стр см рис табл пос дер пер пл просп наб тыс проф доц акад ген зам
нач корп оф тел напр оз кв ст св сев юж зап вост мл
""".split())

# Сокращения, которыми предложение может и закончиться: "и др.", "т.д.", "22 руб."
CAN_END = {"др", "пр", "обл"}
CAN_END_AFTER_NUMBER = {"руб", "коп", "шт", "г", "гг", "в", "вв", "млн", "млрд", "трлн"}
CAN_END_AFTER_T = {"д", "п"}  # т.д., т.п.

# Слова, с которых после такого сокращения вероятно начинается новое предложение
SENTENCE_STARTERS = set("""
я мы он она оно они это этот эта эти затем потом после однако но также кроме
поэтому тогда теперь далее итого всего кроме таким впоследствии позже сейчас
""".split())

SHORTENINGS = NEVER_END | CAN_END | CAN_END_AFTER_NUMBER | CAN_END_AFTER_T

# После этих сокращений обычно идёт имя собственное
BEFORE_PROPER = {"г", "гор", "ул", "пос", "дер", "с", "пер", "просп", "наб", "пл",
                 "им", "тов", "оз", "р"}
# Слова, которые не являются названием, даже если стоят после "г.", "с." и т.п.
NOT_PROPER = {"и", "а", "в", "на", "по", "с", "к", "о", "у", "не", "из", "за", "от",
              "до", "для", "рождения", "рожд", "г", "ул", "им", "д", "кв"}

PROPER_TAGS = {"Geox", "Name", "Surn", "Patr", "Orgn", "Trad"}
HYPHEN_SMALL = {"на", "де", "ла", "ле", "эль", "аль", "ан", "сюр"}

WORD_RE = re.compile(r"[^\W\d_]+(?:-[^\W\d_]+)*")
# строка кончается на "слово-", продолжение слова в начале следующей строки
WRAPPED_RE = re.compile(
    r"(?<=[^\W\d_]-)[ \t]*\n([ \t]*)([^\W\d_]\S*)([ \t]*)(?=([^\n]?))")
ROMAN_RE = re.compile(r"(?=[ivxl])(?:xl|l?x{0,3})(?:ix|iv|v?i{0,3})")
# прилагательное в названии области или края: "Московской области"
REGION_RE = re.compile(
    r"\b(?!\w*(?:ческ|городск|сельск))\w+(?:ск|цк)(?:ий|ая|ой|ого|ому|ую|им|ом|ою)"
    r"(?=\s+(?:област(?:ь|и|ью)|край|края|краю|краем|крае)\b)")
# слова, после которых название в кавычках пишется с заглавной
ORG_WORDS = re.compile(
    r"(?:обществ|фирм|компани|завод|фабрик|газет|журнал|предприяти|кооператив)\w{0,3}")
PHRASES = [re.compile(p, re.IGNORECASE) for p in (
    r"\b(?:нижн|велик)(?:ий|его|ему|им|ем)\s+новгород(?:а|у|ом|е)?\b",
    r"\bнабережны(?:е|х|м|ми)\s+челн(?:ы|ов|ам|ами|ах)\b",
    r"\bроссийск(?:ая|ой|ую|ою)\s+федераци(?:я|и|ю|ей)\b",
    r"\bсоветск(?:ий|ого|ому|им|ом)\s+союз(?:а|у|ом|е)?\b",
)]


def read_dos_text(path):
    data = Path(path).read_bytes()
    if data.startswith((b"\xd0\xcf\x11\xe0", b"PK\x03\x04", b"%PDF", b"{\\rtf")):
        raise ValueError("это не текстовый DOS-файл (DOC/DOCX/PDF/RTF)")
    if data.startswith((b"\xef\xbb\xbf", b"\xff\xfe", b"\xfe\xff")):
        raise ValueError("файл уже в Unicode, а не в CP866")
    data = data.split(b"\x1a")[0]  # маркер конца файла DOS
    if data and data.count(0) / len(data) > 0.01:
        raise ValueError("похоже на двоичный файл")
    text = data.decode("cp866")
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    text = re.sub(r"\x1b.?", "", text)  # управляющие коды принтера
    return re.sub(r"[\x00-\x08\x0b\x0e-\x1f\x7f]", "", text)


def read_docx_text(path):
    lines = []
    for paragraph in Document(str(path)).paragraphs:
        text = ""
        for node in paragraph._p.iter(qn("w:t"), qn("w:tab"), qn("w:br")):
            if node.tag == qn("w:t"):
                text += node.text or ""
            elif node.tag == qn("w:br"):
                text += "\f" if node.get(qn("w:type")) == "page" else "\n"
            elif node.getparent().tag == qn("w:r"):
                text += "\t"
        lines.append(text.replace("\xa0", " "))
    return "\n".join(lines)


def read_source(path):
    with open(path, "rb") as stream:
        is_zip = stream.read(4) == b"PK\x03\x04"
    return read_docx_text(path) if is_zip else read_dos_text(path)


def is_upper_text(text):
    letters = [c for c in text if c.isalpha()]
    return bool(letters) and sum(c.isupper() for c in letters) / len(letters) > 0.7


def load_user_dictionary(path):
    path = Path(path)
    if not path.exists():
        return {}
    raw = path.read_bytes()
    try:
        content = raw.decode("utf-8-sig")
    except UnicodeDecodeError:
        content = raw.decode("cp1251")
    words = (line.strip() for line in content.splitlines())
    return {w.lower(): w for w in words if w and not w.startswith("#")}


def remove_empty_dictionary(path):
    path = Path(path)
    try:
        if path.exists() and not load_user_dictionary(path):
            path.unlink()
    except (OSError, UnicodeError):
        pass


def unwrap_word(match):
    indent, tail, _, rest = match.groups()
    return tail + ("\n" + indent if rest else "")


class WordSpeller:

    RUSSIAN = 1049
    def __init__(self):
        import win32com.client
        self.word = win32com.client.DispatchEx("Word.Application")
        try:
            self.word.Visible = False
            self.word.DisplayAlerts = 0
            self.word.Documents.Add()
            self.dictionary = self.word.Languages(self.RUSSIAN).ActiveSpellingDictionary
            if self.check("москва") or not self.check("Москва"):
                raise RuntimeError("русская проверка орфографии Word не работает")
        except Exception:
            self.close()
            raise

    def check(self, word):
        return bool(self.word.CheckSpelling(
            word, IgnoreUppercase=False, MainDictionary=self.dictionary))

    def close(self):
        try:
            self.word.Quit(0)
        except Exception:
            pass


class CaseFixer:
    def __init__(self, morph, user_words=None, speller=None):
        self.morph = morph
        self.user = user_words or {}
        self.speller = speller
        self.cache = {}
        self.spell_cache = {}

    def tags(self, word):
        if word not in self.cache:
            if self.morph.word_is_known(word):
                self.cache[word] = [set(p.tag.grammemes) for p in self.morph.parse(word)]
            else:
                self.cache[word] = []
        return self.cache[word]

    def has_tag(self, word, tag):
        return any(tag in g for g in self.tags(word))

    def always_proper(self, word):
        tags = self.tags(word)
        return bool(tags) and all(g & PROPER_TAGS for g in tags)

    def spelled_case(self, word):
        if word not in self.spell_cache:
            found = None
            for variant in (word, self.capitalize_name(word), word.upper()):
                if self.speller.check(variant):
                    found = variant
                    break
            self.spell_cache[word] = found
        return self.spell_cache[word]

    def word_case(self, word):
        if len(word) < 2 or word in SHORTENINGS:
            return word
        if self.speller:
            found = self.spelled_case(word)
            if found is not None:
                return found
        tags = self.tags(word)
        if tags and all("Abbr" in g and g & {"Orgn", "Geox"} for g in tags):
            return word.upper()
        if self.always_proper(word):
            return self.capitalize_name(word)
        if not tags and self.looks_like_abbreviation(word):
            return word.upper()
        return word

    @staticmethod
    def looks_like_abbreviation(word):
        consonant = "[бвгджзклмнпрстфхцчшщ]"
        return (2 <= len(word) <= 6 and word not in {"млн", "млрд", "трлн", "тчк", "зпт"}
                and re.fullmatch(f"{consonant}+|[а-яё]*{consonant}{{3}}", word) is not None)

    @staticmethod
    def capitalize_name(word):
        parts = word.split("-")
        return "-".join(p if i and p in HYPHEN_SMALL else p[:1].upper() + p[1:]
                        for i, p in enumerate(parts))

    def fix(self, text):
        # слово, разорванное по дефису, склеиваем до проверки регистра
        text = WRAPPED_RE.sub(unwrap_word, text.lower())
        matches = list(WORD_RE.finditer(text))
        words = [m.group() for m in matches]
        gaps = [text[(matches[i - 1].end() if i else 0):m.start()]
                for i, m in enumerate(matches)]
        result = list(words)

        for i, word in enumerate(words):
            if ROMAN_RE.fullmatch(word) and (
                    len(word) > 1 or re.match(r"\s*(?:в\.|век)", text[matches[i].end():])):
                result[i] = word.upper()
            else:
                result[i] = self.word_case(word)

        self._after_markers(text, matches, words, gaps, result)
        self._patronymics(words, gaps, result)
        self._initials(text, matches, words, gaps, result)

        for i in range(1, len(words)):  # ООО "Вектор", газета «Правда»
            previous = result[i - 1]
            if re.fullmatch(r"\s*[\"«„“]", gaps[i]) and (
                    (len(previous) > 1 and previous.isupper())
                    or ORG_WORDS.fullmatch(words[i - 1])):
                result[i] = result[i][:1].upper() + result[i][1:]

        for i, word in enumerate(words):
            if self._starts_sentence(i, words, gaps):
                result[i] = result[i][:1].upper() + result[i][1:]
            if word in self.user:
                fixed = self.user[word]
                if self._starts_sentence(i, words, gaps):
                    fixed = fixed[:1].upper() + fixed[1:]
                result[i] = fixed

        chars = list(text)
        for m, new in zip(matches, result):
            if len(new) == len(m.group()):
                chars[m.start():m.end()] = new
        text = "".join(chars)
        text = REGION_RE.sub(lambda m: m[0][:1].upper() + m[0][1:], text)
        for phrase in PHRASES:
            text = phrase.sub(
                lambda m: re.sub(r"(^|\s)(\w)", lambda c: c[1] + c[2].upper(), m[0]), text)
        return text

    @staticmethod
    def _starts_sentence(i, words, gaps):
        gap = gaps[i]
        if i == 0 or re.search(r"\n[ \t]*\n|\f", gap):
            return True
        end = None
        for end in re.finditer(r"[.!?…]+(?=[\s\"'»“”)\]])", gap):
            pass
        if end is None or re.search(r"\d", gap[end.end():]):
            return False
        if end.group() == "." and end.start() == 0:
            prev = words[i - 1]
            before = gaps[i - 1]  # то, что стоит перед сокращением
            can_end = (
                prev in CAN_END
                or (prev in CAN_END_AFTER_NUMBER and (
                    re.search(r"\d[ \t]*\n?[ \t]*$", before)
                    or (i >= 2 and (words[i - 2] in {"тыс", "млн", "млрд"}
                                    or ROMAN_RE.fullmatch(words[i - 2])))))
                or (prev in CAN_END_AFTER_T and i >= 2 and words[i - 2] == "т"))
            if can_end:
                return words[i] in SENTENCE_STARTERS
            if len(prev) == 1 or prev in SHORTENINGS:
                return False
        return True

    def _after_markers(self, text, matches, words, gaps, result):
        for i in range(1, len(words)):
            marker, word = words[i - 1], words[i]
            if marker not in BEFORE_PROPER or not re.fullmatch(r"\.[ \t]*\n?[ \t]*", gaps[i]):
                continue
            before = text[:matches[i - 1].start()].rstrip()
            if before[-1:].isdigit() or word in NOT_PROPER or len(word) < 2:
                continue
            if (i + 1 < len(words) and self.has_tag(word, "ADJF")
                    and self.has_tag(words[i + 1], "Geox")):
                result[i] = self.capitalize_name(word)
                result[i + 1] = self.capitalize_name(words[i + 1])
                continue
            tags = self.tags(word)
            if not tags or any(g & PROPER_TAGS for g in tags):
                if result[i] != word.upper():
                    result[i] = self.capitalize_name(word)

    def _patronymics(self, words, gaps, result):
        def joined(i):
            return re.fullmatch(r"[ \t]*\n?[ \t]*", gaps[i]) is not None

        for i, word in enumerate(words):
            if not self.has_tag(word, "Patr"):
                continue
            result[i] = self.capitalize_name(word)
            if i >= 1 and joined(i) and self.has_tag(words[i - 1], "Name"):
                result[i - 1] = self.capitalize_name(words[i - 1])
                if i >= 2 and joined(i - 1) and self.has_tag(words[i - 2], "Surn"):
                    result[i - 2] = self.capitalize_name(words[i - 2])
            if i + 1 < len(words) and joined(i + 1) and self.has_tag(words[i + 1], "Surn"):
                result[i + 1] = self.capitalize_name(words[i + 1])

    def _initials(self, text, matches, words, gaps, result):
        def is_initial(i):
            return (len(words[i]) == 1 and "а" <= words[i] <= "я"
                    and text[matches[i].end():matches[i].end() + 1] == ".")

        def close(i):
            return re.fullmatch(r"\.[ \t]*", gaps[i]) is not None

        def surname(i):
            w = words[i]
            return len(w) > 2 and w not in SHORTENINGS and (
                not self.tags(w) or self.has_tag(w, "Surn"))

        def apply(indexes, name_index):
            for k in indexes:
                result[k] = words[k].upper()
            result[name_index] = self.capitalize_name(words[name_index])

        n = len(words)
        i = 0
        while i < n:
            if not is_initial(i):
                i += 1
                continue
            j = i + 1
            while j < n and is_initial(j) and close(j):
                j += 1
            group = range(i, j)
            if len(group) <= 2:
                single_marker = len(group) == 1 and words[i] in BEFORE_PROPER
                if j < n and close(j) and surname(j) and not single_marker:
                    apply(group, j)
                elif (len(group) == 2 and i > 0 and surname(i - 1)
                      and re.fullmatch(r"[ \t]+", gaps[i])):
                    apply(group, i - 1)
            i = j


def block_kind(lines):
    if all(len(line) - len(line.lstrip()) >= 15 for line in lines):
        return "center"
    return "text"


def join_lines(lines):
    indent = lines[0][:len(lines[0]) - len(lines[0].lstrip())]
    result = ""
    for line in lines:
        part = " ".join(line.split())
        if not result:
            result = part
        elif re.search(r"[^\W\d_]-$", result):
            result += part
        else:
            result += " " + part
    return indent + result


def split_blocks(text):
    blocks = []
    for page_number, page in enumerate(text.expandtabs(8).split("\f")):
        if page_number:
            if blocks and blocks[-1][0] == "blank":
                blocks.pop()
            blocks.append(("page", []))
        lines = []
        for line in page.strip("\n").split("\n") + [""]:
            line = line.rstrip()
            if line:
                lines.append(line)
                continue
            if lines:
                blocks.append((block_kind(lines), lines))
                lines = []
            if blocks and blocks[-1][0] not in ("blank", "page"):
                blocks.append(("blank", []))
    while blocks and blocks[-1][0] in ("blank", "page"):
        blocks.pop()
    return blocks


def set_font(target, name):
    target.font.name = name
    fonts = target.element.get_or_add_rPr().get_or_add_rFonts()
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        fonts.set(qn(attr), name)


def save_docx(text, path):
    doc = Document()
    section = doc.sections[0]
    section.page_width, section.page_height = Mm(210), Mm(297)
    section.left_margin = section.right_margin = Mm(15)
    section.top_margin = section.bottom_margin = Mm(15)

    style = doc.styles["Normal"]
    set_font(style, FONT_NAME)
    style.font.size = Pt(FONT_SIZE)
    fmt = style.paragraph_format
    fmt.space_before = fmt.space_after = Pt(0)
    fmt.line_spacing = 1.0

    for kind, lines in split_blocks(text):
        if kind == "blank":
            doc.add_paragraph()
        elif kind == "page":
            doc.add_page_break()
        elif kind == "text":
            paragraph = doc.add_paragraph(join_lines(lines))
            paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        else:
            for line in lines:
                doc.add_paragraph(line.strip()).alignment = WD_ALIGN_PARAGRAPH.CENTER
    doc.save(str(path))


def free_name(source):
    target = source.with_suffix(".docx")
    n = 1
    while target.exists():
        target = source.with_name(f"{source.stem}_{n}.docx")
        n += 1
    return target


def convert_file(source, fixer):
    source = Path(source)
    target = free_name(source)
    text = read_source(source)
    if is_upper_text(text):
        text = fixer.fix(text)
    save_docx(text, target)
    return target


def app_dir():
    base = sys.executable if getattr(sys, "frozen", False) else __file__
    return Path(base).resolve().parent


def create_morph():
    import pymorphy3
    import pymorphy3_dicts_ru
    return pymorphy3.MorphAnalyzer(path=pymorphy3_dicts_ru.get_path())


def main():
    import tkinter as tk
    from tkinter import filedialog, messagebox

    root = tk.Tk()
    root.withdraw()
    files = sys.argv[1:] or filedialog.askopenfilenames(
        title="Выберите файлы для конвертации",
        filetypes=[("Все файлы", "*.*"), ("Тексты и документы", "*.txt *.doc *.docx")])
    if not files:
        return

    root.title("Конвертация")
    root.geometry("480x90")
    status = tk.Label(root, text="Загрузка словаря...", wraplength=460)
    status.pack(expand=True)
    root.deiconify()
    root.update()

    speller = None
    try:
        morph = create_morph()
        user_words = load_user_dictionary(app_dir() / DICT_NAME)
        status.config(text="Запуск проверки орфографии Word...")
        root.update()
        try:
            speller = WordSpeller()
            engine = "Проверка орфографии: Microsoft Word."
        except Exception as exc:
            engine = f"Word недоступен, использован встроенный словарь.\n({exc})"
        fixer = CaseFixer(morph, user_words, speller)
        done, errors = 0, []
        for n, name in enumerate(files, 1):
            status.config(text=f"{n} из {len(files)}: {Path(name).name}")
            root.update()
            try:
                convert_file(name, fixer)
                done += 1
            except Exception as exc:
                errors.append(f"{Path(name).name}: {exc}")
    except Exception as exc:
        messagebox.showerror("Ошибка", str(exc))
        return
    finally:
        if speller:
            speller.close()
        remove_empty_dictionary(app_dir() / DICT_NAME)

    message = f"Готово: {done} из {len(files)}.\nФайлы DOCX лежат рядом с исходными."
    message += "\n" + engine
    if errors:
        message += "\n\nНе обработаны:\n" + "\n".join(errors[:15])
        if len(errors) > 15:
            message += f"\n...и ещё {len(errors) - 15}"
        messagebox.showwarning("Результат", message)
    else:
        messagebox.showinfo("Результат", message)
    root.destroy()


if __name__ == "__main__":
    main()
