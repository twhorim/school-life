"""apps-script 폴더의 코드를 build.html 안내 페이지의 코드 칸에 넣는다.

코드를 고친 뒤 저장소 폴더에서 실행:  python apps-script/embed.py
build.html의 <textarea data-src="파일명"> 칸 내용을 그 파일로 바꾼다 (여러 번 실행해도 같음).
"""
import html
import pathlib
import re

here = pathlib.Path(__file__).resolve().parent
page = here.parent / "build.html"
text = page.read_text(encoding="utf-8")


def fill(m):
    src = (here / m.group(2)).read_text(encoding="utf-8").replace("\r\n", "\n").rstrip("\n")
    return m.group(1) + html.escape(src, quote=False) + m.group(3)


new, n = re.subn(r'(<textarea[^>]*data-src="([^"]+)"[^>]*>)(?:.*?)(</textarea>)', fill, text, flags=re.S)
page.write_text(new, encoding="utf-8", newline="\n")
print(f"{n}개 코드 칸을 채움: {page.name}")
