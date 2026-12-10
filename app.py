import io
import re
import shutil
import subprocess
import tempfile
import zipfile
from pathlib import Path, PurePosixPath

import streamlit as st

MAX_UPLOAD = 50 * 1024 * 1024
MAX_EXPANDED = 200 * 1024 * 1024


def convert(name, data, main_path='', citeproc=True):
    if len(data) > MAX_UPLOAD:
        raise ValueError('The upload must be no larger than 50 MB.')
    if not shutil.which('pandoc'):
        raise ValueError('Pandoc is not installed. See the setup instructions in the README.')
    with tempfile.TemporaryDirectory() as temp:
        root = Path(temp)
        suffix = Path(name).suffix.lower()
        if suffix == '.tex':
            main = root / 'input.tex'
            main.write_bytes(data)
        elif suffix == '.zip':
            with zipfile.ZipFile(io.BytesIO(data)) as archive:
                items = archive.infolist()
                if len(items) > 2000 or sum(i.file_size for i in items) > MAX_EXPANDED:
                    raise ValueError('The ZIP exceeds 2,000 files or 200 MB uncompressed.')
                for item in items:
                    path = PurePosixPath(item.filename.replace('\\', '/'))
                    if path.is_absolute() or '..' in path.parts or (item.external_attr >> 16) & 0o170000 == 0o120000:
                        raise ValueError('The ZIP contains an unsafe path or symbolic link.')
                archive.extractall(root)
            tex = sorted(p for p in root.rglob('*.tex') if '__MACOSX' not in p.parts)
            if main_path.strip():
                main = (root / main_path.strip()).resolve()
                if not main.is_relative_to(root) or main not in tex:
                    raise ValueError('Main file path was not found in the ZIP.')
            else:
                candidates = [p for p in tex if re.search(r'\\documentclass(?:\[.*?\])?\s*\{', p.read_text(errors='replace'))]
                if len(candidates) == 1:
                    main = candidates[0]
                elif len(tex) == 1:
                    main = tex[0]
                else:
                    raise ValueError('Could not identify one main .tex file. Enter its path inside the ZIP.')
        else:
            raise ValueError('Upload a .tex or .zip file.')
        output = root / 'output.docx'
        cmd = ['pandoc', str(main), '-f', 'latex', '-t', 'docx', '-o', str(output), '--resource-path', f'{main.parent}:{root}']
        if citeproc:
            cmd.append('--citeproc')
        try:
            result = subprocess.run(cmd, cwd=main.parent, capture_output=True, text=True, timeout=90)
        except subprocess.TimeoutExpired as exc:
            raise ValueError('Conversion timed out after 90 seconds.') from exc
        if result.returncode:
            raise ValueError('Conversion failed: ' + (result.stderr.strip() or 'Check the LaTeX source.')[:3000])
        if re.search(r'Could not load include file', result.stderr, re.IGNORECASE):
            raise ValueError('A referenced section file is missing. Upload the complete LaTeX project as a ZIP, including all files used by input and include. Pandoc reported: ' + result.stderr.strip()[:2000])
        return output.read_bytes(), result.stderr.strip()


st.set_page_config(page_title='LaTeX to Word', page_icon='📄', layout='centered')
st.title('LaTeX to Word')
st.write('Convert a LaTeX manuscript into an editable Word document.')
st.info('Upload a .tex file, or a ZIP containing your main file, figures, bibliography and included files. Keep their relative paths unchanged.')
upload = st.file_uploader('Choose your LaTeX file or project ZIP', type=['tex', 'zip'])
main_path = st.text_input('Main .tex file path inside ZIP (optional)', placeholder='e.g. manuscript/main.tex', help='Required if the ZIP contains more than one possible main file.')
citations = st.checkbox('Process citations and bibliography', value=True)
if st.button('Convert to DOCX', type='primary', disabled=upload is None):
    try:
        with st.spinner('Converting your document...'):
            data, notes = convert(upload.name, upload.getvalue(), main_path, citations)
        st.success('Conversion complete. Download your Word document below.')
        st.download_button('Download Word document', data=data, file_name=Path(upload.name).stem + '.docx', mime='application/vnd.openxmlformats-officedocument.wordprocessingml.document')
        if notes:
            with st.expander('Conversion notes', expanded=True):
                st.code(notes)
    except (ValueError, zipfile.BadZipFile) as exc:
        st.error(str(exc) or 'The ZIP file is invalid.')
st.divider()
st.caption('Supported equations are converted to editable Word equations. Custom commands, complex tables, figures, citations and formatting may require manual correction. Review the output before use.')
st.caption('Files are processed on the machine hosting the app and temporary files are removed after conversion. Only use trusted input; this app is not hardened for untrusted public uploads.')
