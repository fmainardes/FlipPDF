# FlipPDF

Utilitário local para Windows desenvolvido por Filipe Mainardes. Organiza páginas de PDFs e imagens, corrige perspectiva, aplica filtros e exporta para PDF, PNG ou JPEG. O processamento é local e os arquivos de origem são preservados.

## Rodar pelo código-fonte

Use o Python 3.12 no Windows. Abra o terminal na pasta do projeto.

```powershell
py -3.12 -m pip install -r requirements.txt
py -3.12 pdf-tools.py
```

## Recursos opcionais

- **OCR em português** requer OCRmyPDF, Tesseract e o idioma português (`por.traineddata`). Ao rodar pelo código-fonte, instale o OCRmyPDF com `py -3.12 -m pip install -r requirements-ocr.txt`. Configure o caminho do Tesseract no aplicativo. O OCR é aplicado somente às páginas marcadas durante a exportação para PDF.
- **Compactar PDF** requer Ghostscript. Configure o caminho do executável no aplicativo.

Configurações e recuperação de sessão ficam em `%LOCALAPPDATA%\FlipPDF`. A recuperação guarda referências aos documentos e os ajustes de cada página.

## Compilar

Execute `gerar-executavel.bat`. O script verifica as dependências de compilação e usa o PyInstaller para criar `dist\FlipPDF.exe` com as bibliotecas Python, incluindo o OCRmyPDF. Tesseract e Ghostscript continuam externos.

## Licença

Copyright © 2026 Filipe Mainardes.

O código do FlipPDF é distribuído sob a **GNU Affero General Public License,
versão 3** (AGPL-3.0-only). Consulte o texto completo em [LICENSE](LICENSE).

## Dependências de terceiros

Revise as licenças antes de redistribuir o executável e inclua os avisos exigidos. O [PyMuPDF](https://pymupdf.readthedocs.io/en/latest/about.html) é oferecido sob AGPL ou licença comercial.
