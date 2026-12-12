import ast
import base64
import io
from pathlib import Path
import sys
import types
import unittest
import zipfile

# Import converter functions without running Streamlit's page.
sys.modules.setdefault('streamlit', types.ModuleType('streamlit'))
source = Path('app.py').read_text()
namespace = {'__file__': str(Path('app.py').resolve())}
exec(compile(source.split("st.set_page_config(")[0], 'app.py', 'exec'), namespace)

PNG = base64.b64decode('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVQIHWP4z8DwHwAFgAI/ScLttAAAAABJRU5ErkJggg==')

class ConversionTest(unittest.TestCase):
    def test_equations_figure_table_citation_and_chapter_reset(self):
        latex = r'''\documentclass{report}
\addbibresource{refs.bib}
\begin{document}
\chapter{First}
See Eq.~\eqref{eq:first}, Figure~\ref{fig:a}, Table~\ref{tab:a}, and \cite{smith2020}.
\begin{equation}\label{eq:first}E=mc^2\end{equation}
\begin{equation}a=b\end{equation}
\begin{equation*}x=y\end{equation*}
\begin{figure}\includegraphics{plot.png}\caption{Test figure}\label{fig:a}\end{figure}
\begin{table}\caption{Test table}\label{tab:a}\begin{tabular}{cc} A&B\\C&D\end{tabular}\end{table}
\chapter{Second}
Equation~\eqref{eq:second} follows.
\begin{equation}\label{eq:second}c=d\end{equation}
\printbibliography
\end{document}'''
        bib = '@article{smith2020, author={Smith, Jane}, title={Test article}, journal={Journal}, year={2020}}'
        buffer = io.BytesIO()
        with zipfile.ZipFile(buffer, 'w') as z:
            z.writestr('main.tex', latex)
            z.writestr('refs.bib', bib)
            z.writestr('plot.png', PNG)
        result, notes = namespace['convert']('test.zip', buffer.getvalue(), 'main.tex')
        with zipfile.ZipFile(io.BytesIO(result)) as z:
            xml = z.read('word/document.xml').decode()
        self.assertIn('(1.1)', xml)
        self.assertIn('(1.2)', xml)
        self.assertIn('(2.1)', xml)
        self.assertNotIn('(1.3)', xml)
        self.assertIn('Figure 1.1:', xml)
        self.assertIn('Table 1.1:', xml)
        self.assertIn('Smith', xml)
        self.assertIn('2020', xml)
        self.assertIn('oMath', xml)
        self.assertIn('bookmarkStart', xml)
        self.assertIn('hyperlink', xml)
        import xml.etree.ElementTree as ET
        root = ET.fromstring(xml)
        w = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
        anchors = {e.get(w + 'anchor') for e in root.iter(w + 'hyperlink')}
        bookmarks = {e.get(w + 'name') for e in root.iter(w + 'bookmarkStart')}
        for name in ('eq:first', 'eq:second', 'fig:a', 'tab:a'):
            self.assertIn(name, anchors)
            self.assertIn(name, bookmarks)
        self.assertIn('ref-smith2020', anchors)
        self.assertIn('ref-smith2020', bookmarks)

    def test_align_notag_equations_are_editable_and_referenced(self):
        latex = r"""\documentclass{report}
\begin{document}\chapter{Example}
References: \eqref{eq:core_peak_area}, \eqref{eq:core_reference_area},
\eqref{eq:core_crushing_area}, \eqref{eq:example_cover_damage}.
\begin{align}
p_{\mathrm{core}}\left(t;-0.003\right) &: \text{core area reaching peak-strength strain} \label{eq:core_peak_area} \\
p_{\mathrm{core}}\left(t;-0.005\right) &: \text{core area reaching the common reference strain} \label{eq:core_reference_area} \\
p_{\mathrm{core}}\left(t;-0.015\right) &: \text{core area reaching the specified} \notag\\
&\quad \text{crushing-strength strain} \label{eq:core_crushing_area}
\end{align}
\begin{align}
D_c &= 0.2 + \frac{0.37-0.25}{0.65-0.25}(0.4-0.2) \notag\\
&= 0.26 \label{eq:example_cover_damage}
\end{align}
\begin{align}
D_{\mathrm{core}} &= 0.4 + \frac{0.85-0.65}{1.00-0.65}(0.6-0.4) \notag\\
&\approx 0.514 \label{eq:example_core_damage}
\end{align}
\begin{align}
D_{\mathrm{extended}} &= \max\left(0.26,0.514,0.38,0.12\right) \notag\\
&= 0.514 \label{eq:example_extended_damage}
\end{align}
\begin{align*} x &= 1 \\ y &= 2 \end{align*}
\end{document}"""
        output, notes = namespace['convert']('main.tex', latex.encode())
        self.assertNotIn('Could not convert TeX math', notes)
        self.assertNotIn('multi-line equation row numbering', notes)
        from xml.etree import ElementTree as ET
        with zipfile.ZipFile(io.BytesIO(output)) as z:
            root = ET.fromstring(z.read('word/document.xml'))
        w = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
        m = '{http://schemas.openxmlformats.org/officeDocument/2006/math}'
        texts = [node.text or '' for node in root.iter(w + 't')]
        anchors = {node.get(w + 'anchor') for node in root.iter(w + 'hyperlink')}
        bookmarks = {node.get(w + 'name') for node in root.iter(w + 'bookmarkStart')}
        for number in ('(1.1)', '(1.2)', '(1.3)', '(1.4)'):
            self.assertGreaterEqual(texts.count(number), 2)
        self.assertIn('(1.5)', texts)
        self.assertIn('(1.6)', texts)
        self.assertNotIn('(1.7)', texts)
        for label in ('eq:core_peak_area', 'eq:core_reference_area',
                      'eq:core_crushing_area', 'eq:example_cover_damage'):
            self.assertIn(label, anchors)
            self.assertIn(label, bookmarks)
        self.assertEqual(len(list(root.iter(m + 'oMath'))), 7)
        math_text = ' '.join(node.text or '' for node in root.iter(m + 't'))
        self.assertIn('crushing-strength strain', math_text)
        self.assertIn('0.26', math_text)

    def test_align_nested_cases_and_custom_tags(self):
        source = r"\begin{align} f(x) &= \begin{cases} 1 & x>0 \\ 0 & x<0 \end{cases} \label{eq:piece} \end{align}"
        transformed, warnings = namespace['normalize_align_environments'](source)
        self.assertEqual(warnings, [])
        self.assertEqual(transformed.count(r'\begin{equation}'), 1)
        self.assertIn(r'\begin{cases}', transformed)
        tagged = r'\begin{align}x &= y \tag{A}\end{align}'
        unchanged, warnings = namespace['normalize_align_environments'](tagged)
        self.assertEqual(tagged, unchanged)
        self.assertTrue(warnings)

    def test_metafile_figures_convert_to_pdf_and_update_latex(self):
        import shutil, subprocess, tempfile
        if not shutil.which('inkscape'):
            self.skipTest('Inkscape is required')
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            media = root / 'assets' / 'media'
            media.mkdir(parents=True)
            svg = media / 'source.svg'
            svg.write_text('<svg xmlns="http://www.w3.org/2000/svg" width="50" height="50"><rect width="50" height="50" fill="red"/></svg>')
            emf = media / 'test.emf'
            result = subprocess.run(['inkscape', str(svg), '--export-filename=' + str(emf)], capture_output=True, timeout=30)
            if result.returncode or not emf.exists():
                self.skipTest('Inkscape cannot generate a test EMF')
            source = r'\includegraphics[width=2in]{assets/media/test.emf}'
            text, note, error = namespace['convert_word_metafiles'](root, source)
            self.assertFalse(error)
            self.assertIn('Converted 1 EMF/WMF', note)
            self.assertIn(r'\includegraphics[width=2in]{assets/media/test.emf.pdf}', text)
            self.assertTrue(emf.exists())
            self.assertTrue((media / 'test.emf.pdf').read_bytes().startswith(b'%PDF-'))

    def test_missing_metafile_is_reported_without_destroying_reference(self):
        import tempfile
        with tempfile.TemporaryDirectory() as directory:
            source = r'\includegraphics{assets/media/missing.emf}'
            text, note, error = namespace['convert_word_metafiles'](Path(directory), source)
            self.assertEqual(text, source)
            self.assertTrue(error)

    def test_unicode_math_font_support_is_added_to_pandoc_document(self):
        source = (r'\documentclass{article}' '\n' r'\usepackage{unicode-math}' '\n'
                  r'\begin{document}' '\n' r'\(\mathbf{\varepsilon}\) and ≤ 𝜆₀ Φ' '\n' r'\end{document}')
        text, note = namespace['improve_word_math_rendering'](source)
        self.assertIn(r'\newunicodechar{≤}', text)
        self.assertIn(r'\newunicodechar{𝜆}', text)
        self.assertIn(r'\newunicodechar{₀}', text)
        self.assertNotIn(r'\newunicodechar{Φ}', text)
        self.assertIn(r'\let\mathbf\symbf', text)
        self.assertIn('font handling', note)

    def test_repairs_only_unique_missing_heading_links(self):
        latex = (r'\hyperref[_Toc194750198]{Overview and motivation}' '\n'
                 r'\hyperref[chapter-1]{Chapter 1}' '\n'
                 r'\hyperref[missing]{Same title}' '\n'
                 r'\hyperref[not-a-heading]{Other thing}' '\n'
                 r'\hyperref[already-valid]{Already linked}' '\n'
                 r'\section{Overview and motivation}\label{overview-and-motivation}' '\n'
                 r'\section{Chapter 1}\label{chapter-1-new}' '\n'
                 r'\section{Same title}\label{same-1}' '\n'
                 r'\section{Same title}\label{same-2}' '\n'
                 r'\section{Already linked}\label{already-valid}')
        result, count = namespace['repair_word_heading_links'](latex)
        self.assertEqual(count, 2)
        self.assertIn(r'\hyperref[overview-and-motivation]{Overview and motivation}', result)
        self.assertIn(r'\hyperref[chapter-1-new]{Chapter 1}', result)
        self.assertIn(r'\hyperref[missing]{Same title}', result)
        self.assertIn(r'\hyperref[not-a-heading]{Other thing}', result)
        self.assertIn(r'\hyperref[already-valid]{Already linked}', result)

    def test_docx_with_broken_toc_link_is_reconnected(self):
        import shutil
        if not shutil.which('pandoc') or not shutil.which('xelatex'):
            self.skipTest('Pandoc and XeLaTeX required')
        from docx import Document
        from docx.oxml import OxmlElement
        from docx.oxml.ns import qn
        word = io.BytesIO()
        doc = Document()
        paragraph = doc.add_paragraph('Contents ')
        link = OxmlElement('w:hyperlink')
        link.set(qn('w:anchor'), '_Toc194750198')
        run = OxmlElement('w:r')
        text = OxmlElement('w:t')
        text.text = 'Overview and motivation'
        run.append(text)
        link.append(run)
        paragraph._p.append(link)
        doc.add_heading('Overview and motivation', level=1)
        doc.save(word)
        latex, project, pdf, warnings, error = namespace['convert_word_to_latex']('test.docx', word.getvalue())
        self.assertIn(rb'\hyperref[overview-and-motivation]{Overview and motivation}', latex)
        self.assertIn('Reconnected 1 internal Word link', warnings)
        with zipfile.ZipFile(io.BytesIO(project)) as z:
            self.assertEqual(z.read('manuscript.tex'), latex)

    def test_tex_error_details_preserve_fatal_error_and_complete_log(self):
        from unittest.mock import patch
        from docx import Document
        import shutil
        if not shutil.which('pandoc') or not shutil.which('xelatex'):
            self.skipTest('Pandoc and XeLaTeX required')
        word = io.BytesIO()
        doc = Document()
        doc.add_paragraph('PDF log test')
        doc.save(word)
        real_run = namespace['subprocess'].run
        transcript = ("LaTeX Warning: Hyper reference `chapter-5' on page 3 undefined.\n" * 90
                      + "! LaTeX Error: File `example.sty' not found.\n"
                      + "l.42 \\usepackage{example}\n" + 'Further details.\n' * 1000)
        def run(args, *a, **kw):
            if args[0] == 'xelatex':
                return types.SimpleNamespace(returncode=1, stdout=transcript, stderr='')
            return real_run(args, *a, **kw)
        with patch.object(namespace['subprocess'], 'run', side_effect=run):
            latex, project, pdf, warnings, error = namespace['convert_word_to_latex']('test.docx', word.getvalue())
        self.assertIsNone(pdf)
        self.assertIn("File `example.sty' not found", error)
        self.assertIn('chapter-5', warnings)
        with zipfile.ZipFile(io.BytesIO(project)) as z:
            self.assertEqual(z.read('conversion_logs/xelatex-pass-1.txt').decode(), transcript)

    def test_reference_warning_does_not_prevent_successful_pdf(self):
        from unittest.mock import patch
        from docx import Document
        import shutil
        if not shutil.which('pandoc') or not shutil.which('xelatex'):
            self.skipTest('Pandoc and XeLaTeX required')
        word = io.BytesIO()
        doc = Document()
        doc.add_paragraph('Reference warning test')
        doc.save(word)
        real_run = namespace['subprocess'].run
        transcript = "LaTeX Warning: Hyper reference `chapter-5' on page 3 undefined on input line 268."
        def run(args, *a, **kw):
            if args[0] == 'xelatex':
                Path(kw['cwd'], 'manuscript.pdf').write_bytes(b'%PDF-1.4\n')
                return types.SimpleNamespace(returncode=0, stdout=transcript, stderr='')
            return real_run(args, *a, **kw)
        with patch.object(namespace['subprocess'], 'run', side_effect=run):
            latex, project, pdf, warnings, error = namespace['convert_word_to_latex']('test.docx', word.getvalue())
        self.assertTrue(pdf.startswith(b'%PDF-'))
        self.assertFalse(error)
        self.assertIn('chapter-5', warnings)
        with zipfile.ZipFile(io.BytesIO(project)) as z:
            self.assertIn('conversion_logs/xelatex-pass-2.txt', z.namelist())

    def test_undefined_hyperlinks_are_nonfatal_warnings(self):
        sample = "LaTeX Warning: Hyper reference `_Toc222317362' on page 3 undefined on input line 272."
        note = namespace['unresolved_hyperref_notes'](sample)
        self.assertIn('_Toc222317362', note)
        self.assertIn('do not by themselves stop PDF compilation', note)

    def test_word_file_larger_than_old_expanded_and_entry_limits(self):
        import shutil
        if not shutil.which('pandoc') or not shutil.which('xelatex'):
            self.skipTest('Pandoc and XeLaTeX are required for Word conversion')
        from docx import Document
        base = io.BytesIO()
        document = Document()
        document.add_paragraph('Large document conversion test.')
        document.save(base)
        output = io.BytesIO()
        with zipfile.ZipFile(io.BytesIO(base.getvalue())) as source, \
                zipfile.ZipFile(output, 'w', zipfile.ZIP_DEFLATED) as target:
            for item in source.infolist():
                target.writestr(item, source.read(item.filename))
            for i in range(5001):
                target.writestr(f'customXml/test_{i:05}.txt', b'')
            with target.open('customXml/large-unused.bin', 'w') as entry:
                for _ in range(201):
                    entry.write(b'0' * (1024 * 1024))
        latex, project, pdf, warnings, error = namespace['convert_word_to_latex'](
            'large.docx', output.getvalue())
        self.assertIn(b'Large document conversion test', latex)
        self.assertTrue(zipfile.is_zipfile(io.BytesIO(project)))

    def test_comments_are_not_marked_and_numbered_labels_are_preserved(self):
        source = r"% \begin{equation}x=y\end{equation}" + "\n" + r"\begin{equation}\label{eq:a}a=b\end{equation}"
        marked = namespace['mark_numbered_equations'](source, [0])
        self.assertEqual(marked.count('wordauto-eq-'), 1)
        self.assertIn(r'\label{eq:a}', marked)
        self.assertTrue(marked.startswith(r'% \begin{equation}'))

    def test_equation_star_with_label_stays_unnumbered(self):
        text = r"\begin{equation*}\label{eq:star} x=y \end{equation*}"
        self.assertEqual(namespace['mark_numbered_equations'](text, [0]), text)

    def test_starred_equation_is_not_modified(self):
        text = r'\begin{equation*} x=y \end{equation*}'
        self.assertEqual(namespace['mark_numbered_equations'](text, [0]), text)

if __name__ == '__main__': unittest.main()
