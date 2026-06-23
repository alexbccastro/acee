from cx_Freeze import setup, Executable
import sys
import os
import docx

base = None
if sys.platform == "win32":
    base = "gui"

# Pasta interna do python-docx, onde fica o arquivo default.docx
# necessário para Document() funcionar corretamente no executável.
docx_dir = os.path.dirname(docx.__file__)
docx_templates = os.path.join(docx_dir, "templates")

build_exe_options = {
    "packages": [
        "tkinter",
        "ttkbootstrap",
        "PIL",
        "openpyxl",
        "docx",
        "docx2pdf",
        "win32com",
        "win32com.client",
        "pythoncom",
        "pywintypes",
        "webbrowser",
        "datetime",
        "os",
        "json",
        "sys"
    ],

    "includes": [
        "ttkbootstrap.widgets",
        "PIL.Image",
        "PIL.ImageTk",
        "openpyxl.styles",
        "openpyxl.utils",
        "docx.oxml",
        "docx.opc",
        "docx.enum",
        "docx.shared",
        "docx.text",
        "docx.table"
    ],

    "include_files": [
        ("gui", "gui"),
        (docx_templates, os.path.join("lib", "docx", "templates"))
    ],

    # Evita que o python-docx fique compactado dentro do library.zip.
    # Isso ajuda a preservar os arquivos internos usados para criar/salvar DOCX.
    "zip_exclude_packages": ["docx"],

    "include_msvcr": True
}

executables = [
    Executable(
        script="acee.py",
        base=base,
        icon=os.path.join("gui", "icon.ico"),
        target_name="ACEE.exe"
    )
]

setup(
    name="ACEE",
    version="1.0.0",
    description="Índice de Acessibilidade e Caminhabilidade em Entornos Escolares",
    options={"build_exe": build_exe_options},
    executables=executables
)
