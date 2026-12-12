# LaTeX to Word

A Streamlit app to convert `.tex` files and ZIP projects to editable Microsoft Word `.docx` files with Pandoc. Supported mathematics becomes editable Word equations. ZIP projects can include figures, included TeX files, and BibTeX bibliographies.

## Run locally

Install Python 3.9 or newer, then run:

```bash
pip install -r requirements.txt
streamlit run app.py
```

The requirements install a bundled Pandoc. Word export uses Pandoc 3.1 or newer. Open the URL Streamlit prints. Upload a `.tex` file, or a ZIP containing the project with its original directory structure. If there are multiple main files, enter the path to the desired file relative to the ZIP root. Choose whether to process citations and download the Word file after conversion.

## Streamlit Community Cloud

Deploy this repository on Streamlit Community Cloud with `app.py` as the main file. `requirements.txt` installs Streamlit, and `packages.txt` installs the system Pandoc package. A GitHub commit alone does not deploy the app.

## Limitations and privacy

The converter numbers ordinary LaTeX equation environments, resolves standard \ref, \eqref and \autoref links to supported equations, figures and tables, and links processed citations to the bibliography when a bibliography is supplied. Chapter-based numbers are supported for report, book and ClemsonThesis classes. Numbers and links are fixed at conversion time; they do not automatically renumber if Word content is edited. Unnumbered equation* environments remain unnumbered. Standard align and align* environments, including \notag and \nonumber rows, are converted to editable aligned Word equations; adjacent rows are grouped by numbered equation. Custom tags, alignat/gather/multline environments, counters, cleveref commands, subfigures and custom document-class numbering require review. Pandoc does not run LaTeX and cannot reproduce every package, custom macro, citation style, complex table, figure, cross-reference or page layout. Check the conversion notes and review the output. References require a supported bibliography and citations in the source. ZIP uploads are limited to 50 MB compressed, 200 MB expanded, and 2,000 entries. Conversion times out after 90 seconds.

Uploads are processed on the server hosting the app; temporary project files are removed after conversion. If hosted online, files are sent to that server. This application is designed for trusted uploads and is not hardened for use as an unrestricted public service. Avoid uploading confidential material to third-party hosting without assessing its privacy practices.

## Word to LaTeX and PDF

Select **Word → LaTeX + PDF**, upload a `.docx` file, and download the generated LaTeX project ZIP and PDF. The ZIP includes extracted images. EMF/WMF figures are converted to vector PDFs for XeLaTeX while the originals are retained. Word uploads are limited to 200 MiB and 1 GiB uncompressed, with at most 20,000 archive entries. Large documents can take several minutes and may require substantial server memory and disk space. Use the standalone `.tex` download together with the assets from the ZIP. Pandoc and XeLaTeX are required; on Debian/Ubuntu install `pandoc inkscape texlive-xetex texlive-latex-extra texlive-fonts-recommended lmodern`. The Streamlit Cloud packages file installs these dependencies. PDF compilation requires a working XeLaTeX installation. The LaTeX ZIP remains available if PDF compilation fails and includes compiler transcripts under `conversion_logs/`. When an internal Word link loses its target, the converter reconnects it only if its displayed text uniquely matches an existing heading. Ambiguous or unmatched targets remain unchanged and are reported; undefined hyperlink warnings do not by themselves stop PDF compilation; inspect the fatal compiler error and log for the cause. Check the result carefully: layout, Word fields, citations, equations, images, and tracked changes may not be reproduced exactly.
