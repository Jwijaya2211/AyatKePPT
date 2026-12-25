import difflib, json, re, urllib.parse, urllib.request
import xml.etree.ElementTree as ET
from pathlib import Path
import win32com.client

CACHE = Path(__file__).with_name("tb_cache")


BOOK_DATA = """
Kejadian|Kej|50|kejad;Keluaran|Kel|40|;Imamat|Im|27|ima;Bilangan|Bil|36|;Ulangan|Ul|34|
Yosua|Yos|24|;Hakim-hakim|Hak|21|hakim;Rut|Rut|4|;1 Samuel|1Sam|31|;2 Samuel|2Sam|24|
1 Raja-raja|1Raj|22|raja;2 Raja-raja|2Raj|25|raja;1 Tawarikh|1Taw|29|;2 Tawarikh|2Taw|36|
Ezra|Ezr|10|;Nehemia|Neh|13|;Ester|Est|10|;Ayub|Ayb|42|;Mazmur|Mzm|150|maz,mz
Amsal|Ams|31|;Pengkhotbah|Pkh|12|peng;Kidung Agung|Kid|8|;Yesaya|Yes|66|;Yeremia|Yer|52|
Ratapan|Rat|5|;Yehezkiel|Yeh|48|;Daniel|Dan|12|;Hosea|Hos|14|;Yoel|Yl|3|;Amos|Am|9|
Obaja|Ob|1|oba;Yunus|Yun|4|;Mikha|Mi|7|mik;Nahum|Nah|3|;Habakuk|Hab|3|;Zefanya|Zef|3|
Hagai|Hag|2|;Zakharia|Za|14|zak;Maleakhi|Mal|4|;Matius|Mat|28|mt;Markus|Mrk|16|mar,mk
Lukas|Luk|24|lk;Yohanes|Yoh|21|yo;Kisah Para Rasul|Kis|28|kisah,kpr;Roma|Rm|16|rom
1 Korintus|1Kor|16|;2 Korintus|2Kor|13|;Galatia|Gal|6|;Efesus|Ef|6|;Filipi|Flp|4|fil
Kolose|Kol|4|;1 Tesalonika|1Tes|5|;2 Tesalonika|2Tes|3|;1 Timotius|1Tim|6|
2 Timotius|2Tim|4|;Titus|Tit|3|;Filemon|Flm|1|;Ibrani|Ibr|13|;Yakobus|Yak|5|
1 Petrus|1Ptr|5|pet;2 Petrus|2Ptr|3|pet;1 Yohanes|1Yoh|5|;2 Yohanes|2Yoh|1|
3 Yohanes|3Yoh|1|;Yudas|Yud|1|;Wahyu|Why|22|wah
"""


def split_number(name):
    return (name[0], name[2:]) if name[0].isdigit() else ("", name)


def clean(s):
    return re.sub(r"[^a-z]", "", s.lower())


BOOKS = []
for row in re.split(r"[;\n]", BOOK_DATA.strip()):
    name, abbr, chapters, extra = row.split("|")
    num, base = split_number(name)
    aliases = {clean(base), clean(abbr)} | {a for a in extra.split(",") if a}
    BOOKS.append(dict(name=name, abbr=abbr, chapters=int(chapters),
                      num=num, full=clean(base), aliases=aliases))


def find_book(num, word):
    pool = [b for b in BOOKS if b["num"] == num]
    hits = [b for b in pool if word in b["aliases"]]
    if not hits:  
        hits = [b for b in pool if b["full"].startswith(word)]
    if not hits:  
        close = difflib.get_close_matches(word, [b["full"] for b in pool], 3, 0.7)
        hits = [b for b in pool if b["full"] in close[:1]]
    if len(hits) == 1:
        return hits[0]
    if not hits:
        hits = [b for b in BOOKS if word in b["aliases"]]
    if hits:
        raise ValueError("Maksudnya: " + " / ".join(b["name"] for b in hits) + "?")
    raise ValueError("Kitab tidak ditemukan.")


def parse(text):
    text = text.strip().lower().replace("–", "-").replace("—", "-")
    m = re.match(r"^([1-3]|i{1,3}(?=[\s.]))?[\s.]*([a-z][a-z\s\-']*?)[\s.]*"
                 r"(\d+)(?:\s*[:.]\s*(\d+)(?:\s*-\s*(\d+))?)?$", text)
    if not m:
        raise ValueError("Format: kej 1 | kej 1:5 | 1 kor 5:6-17")
    num, word, chapter, first, last = m.groups()
    if num and num.startswith("i"):
        num = str(len(num))
    book = find_book(num or "", clean(word))
    chapter = int(chapter)
    first = int(first) if first else None
    last = int(last) if last else first
    if book["chapters"] == 1 and first is None and chapter > 1:
        chapter, first, last = 1, chapter, chapter  
    if not 1 <= chapter <= book["chapters"]:
        raise ValueError(f"{book['name']} hanya punya {book['chapters']} pasal.")
    if first is not None and (first < 1 or last < first):
        raise ValueError("Rentang ayat tidak valid.")
    return book, chapter, first, last


SHORT_BOOKS = {"Ob": (21, "obaja"), "Flm": (25, "filemon"), "2Yoh": (13, "ibu"),
               "3Yoh": (14, "gayus"), "Yud": (25, "yudas")}


def is_right_book(abbr, data):
    if abbr not in SHORT_BOOKS:
        return bool(data)
    count, word = SHORT_BOOKS[abbr]
    opening = (data.get("1", "") + " " + data.get("2", "")).lower()
    counts = (14, 15) if abbr == "3Yoh" else (count,)
    return len(data) in counts and re.search(rf"\b{word}\b", opening) is not None


def request_verses(passage):
    url = "https://alkitab.sabda.org/api/passage.php?" + urllib.parse.urlencode(
        {"passage": passage, "ver": "tb"})
    req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
    raw = urllib.request.urlopen(req, timeout=20).read()
    data = {}
    try:
        for v in ET.fromstring(raw).iter("verse"):
            number, node = v.findtext("number"), v.find("text")
            if number and node is not None:
                data[number.strip()] = " ".join("".join(node.itertext()).split())
    except ET.ParseError:
        pass  
    return data, raw


def get_chapter(book, chapter):
    """Return {verse_number: text}, cached so each chapter downloads once."""
    CACHE.mkdir(exist_ok=True)
    abbr = book["abbr"]
    path = CACHE / f"{abbr}_{chapter}.json"
    data = json.loads(path.read_text(encoding="utf-8")) if path.exists() else {}
    if not is_right_book(abbr, data):  
        queries = [f"{abbr} {chapter}"]
        if book["chapters"] == 1:
            name = book["name"]
            end = 15 if abbr == "3Yoh" else SHORT_BOOKS[abbr][0]  
            queries = [f"{abbr} 1:1-{end}", f"{name} 1:1-{end}", f"{abbr} 1",
                       f"{name} 1", name]
            if abbr == "3Yoh":
                queries += ["3Yoh 1:1-14", "3 Yoh 1", "3Jn 1", "3 John 1", "3Jo 1"]
        tried = []
        for query in queries:
            data, raw = request_verses(query)
            if is_right_book(abbr, data):
                break
            title = re.search(rb"<title>(.*?)</title>", raw)
            got = title.group(1).decode(errors="replace") if title else "?"
            tried.append(f"{query} -> {got} ({len(data)} ayat)")
        else:
            raise ValueError(f"Server tidak mengirim kitab yang benar. Percobaan: " + "; ".join(tried))
        path.write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    return {int(k): v for k, v in data.items()}


def pt(cm):
    return cm * 72 / 2.54


def rgb(r, g, b):
    return r + (g << 8) + (b << 16)


def setup_box(shape, pres, left, top, width, height, anchor):
    sx = pres.PageSetup.SlideWidth / pt(33.867)
    sy = pres.PageSetup.SlideHeight / pt(19.05)
    tf = shape.TextFrame
    shape.TextFrame2.AutoSize = 0  
    tf.WordWrap = -1
    tf.MarginLeft = tf.MarginRight = pt(0.25)
    tf.MarginTop = tf.MarginBottom = pt(0.13)
    tf.VerticalAnchor = anchor  
    shape.Left, shape.Top = pt(left) * sx, pt(top) * sy
    shape.Width, shape.Height = pt(width) * sx, pt(height) * sy


def set_text(shape, text, font, size, color):
    rng = shape.TextFrame.TextRange
    rng.Text = text
    rng.Font.Name, rng.Font.Size = font, size
    rng.Font.Color.RGB = color
    para = rng.ParagraphFormat
    para.Alignment = 1  
    para.Bullet.Visible = 0
    para.LineRuleWithin, para.SpaceWithin = -1, 0.9
    para.LineRuleBefore, para.SpaceBefore = 0, 10
    para.SpaceAfter = 0
    level = shape.TextFrame.Ruler.Levels(1)
    level.FirstMargin = level.LeftMargin = 0


def new_slide(pres, title):
    slide = pres.Slides.Add(pres.Slides.Count + 1, 2)  
    slide.FollowMasterBackground = 0
    slide.Background.Fill.Solid()
    slide.Background.Fill.ForeColor.RGB = rgb(0, 0, 0)
    head, body = slide.Shapes(1), slide.Shapes(2)
    setup_box(head, pres, 0.97, 0, 29.21, 3.68, 3)
    set_text(head, title, "Aptos Display", 55, rgb(255, 192, 0))
    head.TextFrame2.AutoSize = 2  # shrink on overflow
    setup_box(body, pres, 0.97, 3.48, 32.17, 14.94, 1)
    return slide, body


def make_slides(pres, title, lines, size):
    def write(body, items):
        set_text(body, "\r".join(items), "Aptos", size, rgb(242, 242, 242))

    def overflows(body):
        tf = body.TextFrame
        room = body.Height - tf.MarginTop - tf.MarginBottom
        return tf.TextRange.BoundHeight > room + 1

    slide, body = new_slide(pres, title)
    first_index, current = slide.SlideIndex, []
    for line in lines:
        write(body, current + [line])
        if current and overflows(body):
            write(body, current)  
            body.TextFrame2.AutoSize = 2
            slide, body = new_slide(pres, title)
            current = []
            write(body, [line])
        current.append(line)
    body.TextFrame2.AutoSize = 2  
    return first_index, slide.SlideIndex


def ask_font_size():
    while True:
        answer = input("Ukuran font ayat (disarankan 35, Enter = 35): ").strip()
        if not answer:
            return 35
        if answer.isdecimal() and 10 <= int(answer) <= 100:
            return int(answer)
        print("Masukkan angka 10-100.")


def main():
    size = ask_font_size()
    app = win32com.client.Dispatch("PowerPoint.Application")
    app.Visible = True
    print("Alkitab TB -> PowerPoint. Contoh: kej 1:5-20. Ketik q untuk keluar.")
    while True:
        query = input("\nAyat> ").strip()
        if query.lower() in ("q", "quit", "exit"):
            break
        if not query:
            continue
        try:
            book, chapter, first, last = parse(query)
            verses = get_chapter(book, chapter)
            nums = [n for n in sorted(verses)
                    if first is None or first <= n <= last]
            if not nums:
                raise ValueError(f"Pasal ini hanya sampai ayat {max(verses)}.")
            title = f"{book['name']} {chapter}"
            if first is not None:
                title += f":{nums[0]}"
                if nums[-1] != nums[0]:
                    title += f"-{nums[-1]}"
            pres = app.ActivePresentation if app.Presentations.Count else app.Presentations.Add()
            print(f"Jumlah slide sekarang: {pres.Slides.Count}")
            a, b = make_slides(pres, title, [f"{n} {verses[n]}" for n in nums], size)
            print(f"OK: {title} -> slide {a}" + (f" sampai {b}" if b > a else ""))
            try:
                app.ActiveWindow.View.GotoSlide(a)
            except Exception:
                pass  
        except Exception as e:
            print("Gagal:", e)


if __name__ == "__main__":
    main()
