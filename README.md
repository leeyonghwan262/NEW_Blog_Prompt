# BLOG-PROMPT

블로그 프롬프트 생성기.

## Requirements

- Python 3
- `pyperclip`
- `ttkbootstrap`

Install dependencies:

```bash
pip install pyperclip ttkbootstrap
```

## Usage

Run the application with Python:

```bash
python main.py
```

The interface uses the light **flatly** theme from *ttkbootstrap* with a mint accent color. Text areas appear on a soft white background (`#F8FFFC`) while mint highlights keep the focus. Keyboard shortcuts (Ctrl-Enter to generate, Ctrl-C to copy) and a status bar provide a smooth experience.

All text now uses **Pretendard** with a deep green color (`#253831`) for a consistent look.
Copy and navigation buttons for image templates use a pale mint background (`#daf5eb`),
while the prompt copy button shows white text on a mint background.
Image templates normally show one prompt at a time. Use the mint arrows next to the preview to browse prompts.
The 학점 category's `이미지(학점)` template now displays two prompts at once separated by a dotted line and provides individual copy buttons so turning the page five times reveals them all.

템플릿은 `templates.json` 파일에 정의되어 있습니다. 카테고리는 **학점**, **법률**, **집수리**, **인테리어**, **후기글** 다섯 가지이며 기본 템플릿 외에 모든 카테고리에 **FAQ**와 **소주제 늘리기** 템플릿이 제공됩니다. 학점 카테고리에는 **줄바꿈**과 새 **전문지식 (막글)**·**막글(원고생성)** 템플릿이, 법률·집수리 카테고리에는 **요약** 템플릿이 추가되었고 인테리어에는 `이미지생성` 템플릿이 포함됩니다. 후기글 카테고리에서는 후기 분석과 원고생성 템플릿을 사용할 수 있습니다. 집수리 카테고리에는 선택한 서비스 종류를 드롭다운으로 고른 뒤 해당 장점을 두 가지 랜덤으로 추천해 주는 **고집 장점 추가** 템플릿과, 입력한 공통 정보로 상·하 두 가지 프롬프트를 만들어 각각 복사할 수 있는 **고집 원고생성** 템플릿이 마련되어 있습니다. 기존 이미지 템플릿과 유학 전용 템플릿도 그대로 사용할 수 있습니다.
## Packaging for Windows

A `main.spec` file is included to bundle `templates.json` and exclude unused
Qt dependencies. Build the project with:

```bash
pip install pyinstaller
pyinstaller main.spec
```

If you prefer a one-off command, use:

```bash
pyinstaller --onefile --noconsole --add-data templates.json;. \
            --exclude-module PyQt5 --exclude-module PyQt5.QtWidgets \
            main.py
```

The executable will appear in a `dist/main` folder as `main.exe` with its
accompanying `templates.json`. The installer copies both files into a `main`
subdirectory under the chosen installation path so they remain together after
setup.

### Building an installer

Ensure you have [Inno Setup](https://jrsoftware.org/isinfo.php) installed.
Run `build_and_install.bat` to build `main.exe`, create
`BlogPromptSetup.exe`, and launch the installer automatically.
