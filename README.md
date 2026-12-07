# Convertidor · Mellapps

Conversor de documentos para Windows. Arrastras tus archivos, eliges el formato
y listo. No necesita que el computador tenga Python instalado: el instalador
consigue todo por su cuenta.

![Formatos](https://img.shields.io/badge/formatos-10-7c5cff)
![Windows](https://img.shields.io/badge/Windows-10%20%7C%2011-4d8dff)

## Qué convierte

| Desde | Hacia |
|---|---|
| PDF | Word, EPUB, HTML, texto |
| EPUB | PDF, Word, texto, HTML |
| Word (.docx) | PDF, EPUB, HTML, texto |
| ODT, RTF, Markdown, HTML, TXT | entre ellos y a PDF o EPUB |
| AZW3, MOBI, FB2 | con Calibre instalado |

## Cómo instalarlo

1. Descarga `Instalar Convertidor.exe` desde la sección **Releases**.
2. Ábrelo con doble clic.
3. Si Windows muestra un aviso: **Más información → Ejecutar de todas formas**.
4. Presiona **Instalar** y espera.

Queda el acceso directo en el Escritorio y en el menú Inicio.
Se desinstala desde **Configuración → Aplicaciones**.

## Qué hay en este repositorio

| Archivo | Qué es |
|---|---|
| `Convertidor.pyw` | El programa completo: interfaz, motor de conversión e instalador |
| `instalador_windows.c` | El instalador pequeño en C, que consigue Python y abre el instalador |

## Cómo funciona por dentro

El programa es un solo archivo de Python. Dibuja su propia interfaz animada
sobre un lienzo de Tkinter, sin librerías de diseño externas.

Para convertir, arma un grafo con todos los formatos y busca el camino más
corto entre el que tienes y el que quieres, apoyándose en varios motores:

- **PyMuPDF** — EPUB a PDF, y PDF a texto o HTML
- **pdf2docx** — PDF a Word
- **Pandoc** — el resto de los formatos de texto
- **LibreOffice** y **Calibre** — si están instalados, amplían los formatos

El instalador en C pesa unos 200 KB. Descarga una copia privada de Python
(desde [python-build-standalone](https://github.com/astral-sh/python-build-standalone)),
comprueba su código de seguridad, y la deja dentro de la carpeta del programa.
Así nada se mezcla con el resto del computador y al desinstalar se borra todo.

## Para probarlo sin instalar

Si ya tienes Python 3, puedes revisar que todo funcione:

```
python Convertidor.pyw --probar
```

## Licencia

MIT — puedes usarlo, copiarlo y modificarlo libremente.
