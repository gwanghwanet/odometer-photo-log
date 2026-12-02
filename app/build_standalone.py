#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""app/odo-log.html을 완전한 HTML 문서로 감쌉니다.

- 로컬 서버(app/server.py)는 요청마다 이 함수로 페이지를 만들어 보내므로, 따로 실행할 필요가 없습니다.
- 서버 없이 더블클릭으로 쓸 파일이 필요하면 실행하세요:  python app/build_standalone.py
  프로젝트 맨 위에 odometer-photo-log.html이 생깁니다 (저장소에는 올리지 않는 파일입니다).
"""
import os
import sys

APP_DIR = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(APP_DIR)
SRC = os.path.join(APP_DIR, "odo-log.html")
OUT = os.path.join(ROOT, "odometer-photo-log.html")

HEAD = (
    '<!doctype html>\n<html lang="ko">\n<head>\n<meta charset="utf-8">\n'
    '<meta name="viewport" content="width=device-width,initial-scale=1,viewport-fit=cover">\n'
    '<!-- app/odo-log.html에서 app/build_standalone.py로 만든 문서입니다. 고칠 때는 app/odo-log.html을 고치세요. -->\n'
    "<style>:root{color-scheme:light;padding-top:env(safe-area-inset-top);padding-bottom:env(safe-area-inset-bottom)}"
    "body{margin:0;font:14px system-ui,sans-serif}img{max-width:100%}[hidden]{display:none!important}</style>\n"
)


def build_page() -> str:
    with open(SRC, encoding="utf-8") as f:
        src = f.read()
    marker = '\n<div class="wrap">'
    i = src.index(marker)
    return HEAD + src[:i] + "\n</head>\n<body>\n" + src[i + 1:] + "\n</body>\n</html>\n"


def main() -> None:
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass
    with open(OUT, "w", encoding="utf-8", newline="\n") as f:
        f.write(build_page())
    print(f"만들었습니다: {OUT}")


if __name__ == "__main__":
    main()
