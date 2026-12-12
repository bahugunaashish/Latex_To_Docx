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
