import io
import hashlib
import re
import shutil
import subprocess
import tempfile
import time
import zipfile
from pathlib import Path, PurePosixPath

import streamlit as st
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

MAX_UPLOAD = 50 * 1024 * 1024
MAX_EXPANDED = 200 * 1024 * 1024
MAX_WORD_UPLOAD = 200 * 1024 * 1024
MAX_WORD_EXPANDED = 1024 * 1024 * 1024
MAX_WORD_ENTRIES = 20000



def normalize_clemson(source):
    """Expand Clemson's file and table-of-contents wrappers for Pandoc."""
    # Ignore commented-out commands, but preserve escaped percent signs.
    source = re.sub(r'(?<!\\)%[^\n]*', '', source)
    source = re.sub(r'\\inputfile\s*\{([^{}]+)\}', r'\\input{\1}', source)
    command = re.compile(r'\\addtotoc\s*\{')
    def group(text, pos):
        if pos >= len(text) or text[pos] != '{':
            return None
        depth = 1
        for i in range(pos + 1, len(text)):
            if text[i] == '{' and (i == 0 or text[i-1] != '\\'): depth += 1
            elif text[i] == '}' and (i == 0 or text[i-1] != '\\'):
                depth -= 1
                if depth == 0: return text[pos+1:i], i+1
        return None
    pos = 0
    while True:
        match = command.search(source, pos)
        if not match: break
        first = group(source, match.end()-1)
        if not first: break
        second_start = first[1]
        while second_start < len(source) and source[second_start].isspace(): second_start += 1
        second = group(source, second_start)
        if not second:
            pos = first[1]
            continue
        replacement = second[0]
        source = source[:match.start()] + replacement + source[second[1]:]
        pos = match.start() + len(replacement)
    return source



def clemson_front_page(data, source):
    """Recreate the class-generated title page as editable Word paragraphs."""
    clean = re.sub(r'(?<!\\)%[^\n]*', '', source)
    def field(name):
        match = re.search(r'\\' + name + r'\s*\{([^{}]*)\}', clean)
        return match.group(1).strip() if match else ''
    title, author = field('title'), field('author')
    if not title or not author:
        return data
    doc = Document(io.BytesIO(data))
    originals = list(doc.paragraphs)
    if not originals:
        return data
    anchor = originals[0]
    rows = [title, '', 'A ' + field('documentType'), 'Presented to',
            'the Graduate School of', 'Clemson University', '',
            'In Partial Fulfillment', 'of the Requirements for the Degree',
            field('degree'), field('major'), '', 'by', author,
            ' '.join(x for x in (field('graduationMonth'), field('graduationYear')) if x),
            '', 'Accepted by:']
    chair = field('committeeChair')
    if chair: rows.append(chair + ', Committee Chair')
    for word in ('One', 'Two', 'Three', 'Four', 'Five', 'Six'):
        member = field('committeeMember' + word)
        if member: rows.append(member)
    for index, line in enumerate(rows):
        p = anchor.insert_paragraph_before()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(2)
        run = p.add_run(line)
        run.font.size = Pt(12)
        if index == 0:
            run.bold = True
            p.paragraph_format.space_before = Pt(30)
            p.paragraph_format.space_after = Pt(14)
    page_break = anchor.insert_paragraph_before()
    page_break.add_run().add_break(__import__('docx').enum.text.WD_BREAK.PAGE)
    # Remove the metadata title and author Pandoc created, preserving body paragraphs.
    for p in originals:
        if p.style.name in ('Title', 'Subtitle', 'Author', 'Date'):
            p._element.getparent().remove(p._element)
        else:
            break
    result = io.BytesIO()
    doc.save(result)
    return result.getvalue()


def clemson_caption_lists(data):
    """Add editable caption lists in the order used by the Clemson template."""
    doc = Document(io.BytesIO(data))
    paragraphs = list(doc.paragraphs)
    tables = [p.text.strip() for p in paragraphs if p.style.name == 'Table Caption' and p.text.strip()]
    figures = [p.text.strip() for p in paragraphs if p.style.name == 'Image Caption' and p.text.strip()]
    headings = [p for p in paragraphs if p.style.name == 'Heading 1']
    def find_heading(name):
        return next((p for p in headings if p.text.strip().lower() == name.lower()), None)
    def insert_list(title, items, anchor):
        if not items or anchor is None:
            return
        heading = anchor.insert_paragraph_before(title, style=anchor.style)
        heading.paragraph_format.page_break_before = True
        for caption in items:
            entry = anchor.insert_paragraph_before(caption)
            entry.paragraph_format.space_after = Pt(6)
        anchor.paragraph_format.page_break_before = True
    # List of tables precedes abbreviations; list of figures follows symbols.
    intro = next((p for p in headings if p.text.strip().lower() == 'introduction'), None)
    abbreviations = find_heading('List of Abbreviations')
    symbols = find_heading('List of Symbols')
    insert_list('List of Tables', tables, abbreviations or symbols or intro)
    insert_list('List of Figures', figures, intro)
    output = io.BytesIO()
    doc.save(output)
    return output.getvalue()


def add_table_of_contents(data):
    """Insert a Word TOC field with a useful preview until Word updates it."""
    doc = Document(io.BytesIO(data))
    paragraphs = list(doc.paragraphs)
    anchor = next((p for p in paragraphs if p.text.strip() == 'List of Tables' and p.style.name == 'Heading 1'), None)
    if anchor is None:
        anchor = next((p for p in paragraphs if p.style.name == 'Heading 1' and p.text.strip() == 'Introduction'), None)
    if anchor is None:
        return data
    headings = [p for p in paragraphs if p.style.name in ('Heading 1', 'Heading 2') and p.text.strip()]
    title = anchor.insert_paragraph_before()
    title.paragraph_format.page_break_before = True
    run = title.add_run('Table of Contents')
    run.bold = True
    run.font.size = Pt(16)
    field_start = anchor.insert_paragraph_before()
    field_run = field_start.add_run()
    begin = OxmlElement('w:fldChar'); begin.set(qn('w:fldCharType'), 'begin'); begin.set(qn('w:dirty'), 'true')
    instruction = OxmlElement('w:instrText'); instruction.set(qn('xml:space'), 'preserve')
    instruction.text = r' TOC \o "1-2" \h \z \u '
    separate = OxmlElement('w:fldChar'); separate.set(qn('w:fldCharType'), 'separate')
    field_run._r.extend([begin, instruction, separate])
    for heading in headings:
        item = anchor.insert_paragraph_before(' '.join(heading.text.split()))
        if heading.style.name == 'Heading 2':
            item.paragraph_format.left_indent = Pt(18)
        item.paragraph_format.space_after = Pt(3)
    end = anchor.insert_paragraph_before()
    marker = OxmlElement('w:fldChar'); marker.set(qn('w:fldCharType'), 'end')
    end.add_run()._r.append(marker)
    settings = doc.settings.element
    update = settings.find(qn('w:updateFields'))
    if update is None:
        update = OxmlElement('w:updateFields'); settings.append(update)
    update.set(qn('w:val'), 'true')
    output = io.BytesIO(); doc.save(output)
    return output.getvalue()



def normalize_align_environments(source):
    """Convert align blocks to editable displays with correct row numbering.

    Consecutive unnumbered rows are grouped with the next numbered row.
    Row separators inside nested environments and braces are preserved.
    """
    pattern = re.compile(r"\\begin\s*\{(align\*?)\}(.*?)\\end\s*\{\1\}", re.DOTALL)
    visible = re.sub(r"(?<!\\)%[^\n]*", lambda m: " " * len(m.group(0)), source)
    replacements, warnings = [], []
    for match in pattern.finditer(visible):
        env = match.group(1)
        body = source[match.start(2):match.end(2)]
        if re.search(r'\\(?:tag|intertext|shortintertext|displaybreak)\b', body):
            warnings.append(f'{env} block with custom tag or intertext needs manual review')
            continue
        body = re.sub(r'(?<!\\)%[^\n]*', '', body)
        rows, start, i, depth, nested = [], 0, 0, 0, []
        while i < len(body):
            if body[i] == '\\':
                environment = re.match(r'\\(begin|end)\s*\{([^{}]+)\}', body[i:])
                if environment:
                    command, name = environment.groups()
                    if command == 'begin':
                        nested.append(name)
                    elif nested and nested[-1] == name:
                        nested.pop()
                    i += environment.end()
                    continue
                if body.startswith('\\\\', i) and depth == 0 and not nested:
                    rows.append(body[start:i])
                    i += 2
                    if i < len(body) and body[i] == '*':
                        i += 1
                    spacing = re.match(r'\s*\[[^\]]*\]', body[i:])
                    if spacing:
                        i += spacing.end()
                    start = i
                    continue
                if i + 1 < len(body) and not body[i+1].isalpha():
                    i += 2
                    continue
            if body[i] == '{':
                depth += 1
            elif body[i] == '}':
                depth -= 1
            i += 1
        rows.append(body[start:])
        if depth != 0 or nested:
            warnings.append(f'{env} block has unbalanced nested content; check it manually')
            continue
        groups, pending = [], []
        for row in rows:
            row = row.strip()
            if not row:
                continue
            suppress = env.endswith('*') or bool(re.search(r'\\(?:notag|nonumber)\b', row))
            labels = re.findall(r'\\label\s*\{([^{}]+)\}', row)
            row = re.sub(r'\\(?:notag|nonumber)\b', '', row)
            row = re.sub(r'\\label\s*\{[^{}]+\}', '', row).strip()
            if suppress and labels:
                warnings.append('label on an unnumbered align row cannot be resolved')
            pending.append(row)
            if not suppress:
                groups.append((pending, labels, True))
                pending = []
        if pending:
            groups.append((pending, [], False))
        rendered = []
        for group, labels, numbered in groups:
            kind = 'equation' if numbered else 'equation*'
            aligned = '\\\\\n'.join(group)
            label_text = ''.join('\\label{' + label + '}' for label in labels)
            rendered.append('\\begin{' + kind + '}\n\\begin{aligned}\n' + aligned
                            + '\n\\end{aligned}' + label_text + '\n\\end{' + kind + '}')
        replacements.append((match.start(), match.end(), '\n\n'.join(rendered)))
    for start, end, replacement in reversed(replacements):
        source = source[:start] + replacement + source[end:]
    return source, warnings


def mark_numbered_equations(source, counter):
    """Mark ordinary numbered equations before Pandoc discards their environment.

    Preserve comments and starred equations. Align/gather row numbering and
    custom tags require LaTeX evaluation and are not inferred here.
    """
    visible = re.sub(r"(?<!\\)%[^\n]*", lambda m: " " * len(m.group(0)), source)
    pattern = re.compile(r"(\\begin\s*\{equation\})(.*?)(\\end\s*\{equation\})", re.DOTALL)
    insertions = []
    for match in pattern.finditer(visible):
        if re.search(r"\\(?:notag|nonumber)\b", match.group(2)):
            continue
        counter[0] += 1
        marker = r"\label{wordauto-eq-" + str(counter[0]) + "}"
        insertions.append((match.end(1), marker))
    for position, marker in reversed(insertions):
        source = source[:position] + marker + source[position:]
    return source


def get_pandoc_for_word_export():
    """Use a recent Pandoc; the cross-reference filter needs the Figure API."""
    try:
        import pypandoc
        executable = pypandoc.get_pandoc_path()
    except (ImportError, OSError):
        executable = shutil.which('pandoc')
    if not executable:
        raise ValueError('Pandoc is not installed. Install the requirements or Pandoc 3.1 or newer.')
    version = subprocess.run([executable, '--version'], capture_output=True, text=True, timeout=10)
    match = re.search(r'pandoc\s+(\d+)\.(\d+)', version.stdout)
    if version.returncode or not match or tuple(map(int, match.groups())) < (3, 1):
        raise ValueError('The Word cross-reference converter needs Pandoc 3.1 or newer. Install or update pypandoc-binary.')
    return executable


def preserve_malformed_citations(source, filename):
    """Keep missing-opening-brace citation typos visible without guessing a key."""
    pattern = re.compile(r'\\(?:citealt|citealp|citet|citep|citeauthor|citeyear|cite)\*?[A-Za-z0-9][A-Za-z0-9:._/+-]*\}')
    notes = []
    in_verbatim = False
    output = []
    for line_number, line in enumerate(source.splitlines(keepends=True), 1):
        if in_verbatim:
            output.append(line)
            if re.search(r'\\end\s*\{(?:verbatim\*?|lstlisting|minted)\}', line):
                in_verbatim = False
            continue
        if re.search(r'\\begin\s*\{(?:verbatim\*?|lstlisting|minted)\}', line):
            output.append(line)
            if not re.search(r'\\end\s*\{(?:verbatim\*?|lstlisting|minted)\}', line):
                in_verbatim = True
            continue
        # Mask inline verbatim and LaTeX comments so examples stay unchanged.
        protected = [m.span() for m in re.finditer(r'\\verb\*?(?P<delimiter>[^A-Za-z\s])[^\n]*?(?P=delimiter)', line)]
        for m in re.finditer(r'(?<!\\)%', line):
            if not any(start <= m.start() < end for start, end in protected):
                protected.append((m.start(), len(line)))
                break
        matches = [m for m in pattern.finditer(line)
                   if not any(start <= m.start() < end for start, end in protected)]
        for m in reversed(matches):
            literal = m.group(0)
            # These characters cannot contain the delimiter, so verb is lossless.
            line = line[:m.start()] + r'\verb|' + literal + '|' + line[m.end():]
        for m in matches:
            notes.append(f'{filename}, line {line_number}: malformed citation {m.group(0)} was preserved as literal text; it was not resolved as a citation or linked to a reference.')
        output.append(line)
    return ''.join(output), notes


def normalize_simple_equation_formatting(source, filename):
    """Remove two layout-only constructs unsupported by Pandoc's math reader."""
    visible = re.sub(r'(?<!\\)%[^\n]*', lambda m: ' ' * len(m.group()), source)
    protected = [(m.start(), m.end()) for m in re.finditer(
        r'\\begin\s*\{(verbatim\*?|lstlisting|minted)\}.*?\\end\s*\{\1\}', visible, re.DOTALL)]
    protected += [m.span() for m in re.finditer(r'\\verb\*?(?P<d>[^A-Za-z\s])[^\n]*?(?P=d)', visible)]
    pattern = re.compile(r'\\begin\s*\{(equation\*?)\}(.*?)\\end\s*\{\1\}', re.DOTALL)
    changes, notes = [], []
    for match in pattern.finditer(visible):
        if any(start <= match.start() < end for start, end in protected):
            continue
        body = source[match.start(2):match.end(2)]
        original = body
        # Only a standalone centering declaration at the start of an equation.
        body, center_count = re.subn(r'^(\s*(?:\\label\s*\{[^{}]*\}\s*)*)\\centering\b\s*', r'\1', body, count=1)
        # Remove a final row break only when it is outside nested environments.
        endings = re.search(r'\\\\\s*$', body)
        trailing = bool(endings and not re.search(r'(?<!\\)%', body[endings.start():]))
        if trailing:
            before = body[:endings.start()]
            tokens = re.findall(r'\\(begin|end)\s*\{([^{}]+)\}', before)
            stack = []
            for kind, env in tokens:
                if kind == 'begin': stack.append(env)
                elif stack and stack[-1] == env: stack.pop()
                else: stack.append('unbalanced')
            if not stack:
                body = before + body[endings.end():]
            else:
                trailing = False
        if body != original:
            changes.append((match.start(2), match.end(2), body))
            line = source.count('\n', 0, match.start()) + 1
            reasons = []
            if center_count: reasons.append('removed a centering command inside the equation')
            if trailing: reasons.append('removed a trailing row break')
            notes.append(f'{filename}, line {line}: for Word conversion only, ' + ' and '.join(reasons) + '. Check the equation in Word; the uploaded LaTeX was not changed.')
    for start, end, value in reversed(changes):
        source = source[:start] + value + source[end:]
    return source, notes


def normalize_legacy_math_roman(source, filename):
    """Translate simple legacy roman font groups inside math for Pandoc."""
    visible = re.sub(r'(?<!\\)%[^\n]*', lambda m: ' ' * len(m.group()), source)
    protected = [m.span() for m in re.finditer(
        r'\\begin\s*\{(verbatim\*?|lstlisting|minted)\}.*?\\end\s*\{\1\}', visible, re.DOTALL)]
    protected += [m.span() for m in re.finditer(r'\\verb\*?(?P<d>[^A-Za-z\s])[^\n]*?(?P=d)', visible)]
    # Cover common inline and displayed math delimiters and environments.
    math = re.compile(r'(?<!\\)\$\$.*?(?<!\\)\$\$|(?<!\\)\$(?!\$).*?(?<!\\)\$|'
                      r'\\\(.*?\\\)|\\\[.*?\\\]|'
                      r'\\begin\s*\{(equation\*?|align\*?|alignat\*?|gather\*?|multline\*?|displaymath|math)\}.*?\\end\s*\{\1\}', re.DOTALL)
    legacy = re.compile(r'\{\s*\\rm\s+([A-Za-z]+)\s*\}')
    changes, notes = [], []
    for span in math.finditer(visible):
        if any(start <= span.start() < end for start, end in protected):
            continue
        for match in legacy.finditer(visible, span.start(), span.end()):
            label = match.group(1)
            changes.append((match.start(), match.end(), r'\mathrm{' + label + '}'))
            line = source.count('\n', 0, match.start()) + 1
            notes.append(f'{filename}, line {line}: converted legacy math font group {{\\rm {label}}} to \\mathrm{{{label}}} for editable Word math. Check the equation; the original LaTeX file was not changed.')
    for start, end, replacement in reversed(changes):
        source = source[:start] + replacement + source[end:]
    return source, notes


def replace_missing_figures(source, tex_file, main_dir, root):
    """Mark missing literal image paths with a visible Word figure placeholder."""
    pattern = re.compile(r'\\(includesvg|includegraphics)\*?\s*(\[[^\]]*\])?\s*\{([^{}]+)\}')
    visible = re.sub(r'(?<!\\)%[^\n]*', lambda m: ' ' * len(m.group()), source)
    protected = [m.span() for m in re.finditer(r'\\begin\s*\{(verbatim\*?|lstlisting|minted)\}.*?\\end\s*\{\1\}', visible, re.DOTALL)]
    protected += [m.span() for m in re.finditer(r'\\verb\*?(?P<d>[^A-Za-z\s])[^\n]*?(?P=d)', visible)]
    changes, notes = [], []
    dirs = list(dict.fromkeys([main_dir, tex_file.parent, root]))
    for match in pattern.finditer(visible):
        if any(a <= match.start() < b for a, b in protected):
            continue
        command, options, name = match.groups()
        name = name.strip()
        # Macros and URLs cannot safely be resolved by this literal path check.
        if not name or '\\' in name or '://' in name:
            continue
        if Path(name).suffix:
            names = [name]
        elif command == 'includesvg':
            names = [name + '.svg']
        else:
            names = [name + ext for ext in ('.png', '.jpg', '.jpeg', '.pdf', '.eps', '.svg')]
        candidates = [(directory / candidate).resolve() for directory in dirs for candidate in names]
        if any(p.is_relative_to(root) and p.is_file() for p in candidates):
            continue
        placeholder = root / '_word_missing_figure.png'
        if not placeholder.exists():
            inkscape = shutil.which('inkscape')
            if not inkscape:
                raise ValueError('Missing-figure placeholders require Inkscape on the server.')
            svg = root / '_word_missing_figure.svg'
            svg.write_text('<svg xmlns="http://www.w3.org/2000/svg" width="900" height="360" viewBox="0 0 900 360"><rect x="4" y="4" width="892" height="352" fill="#f5f5f5" stroke="#777" stroke-width="4"/><text x="450" y="180" text-anchor="middle" dominant-baseline="middle" font-family="sans-serif" font-size="36" fill="#333">Figure unavailable - see conversion notes</text></svg>', encoding='utf-8')
            result = subprocess.run([inkscape, str(svg), '--export-filename=' + str(placeholder)], capture_output=True, text=True, timeout=30)
            if result.returncode or not placeholder.is_file():
                raise ValueError('Could not create a missing-figure placeholder: ' + (result.stderr or result.stdout)[-1000:])
        # Common graphicx sizes work for both commands; do not pass SVG-only options.
        kept = [x.strip() for x in (options or '')[1:-1].split(',') if re.match(r'^\s*(?:width|height|keepaspectratio)\s*(?:=|$)', x)]
        option_text = '[' + ','.join(kept) + ']' if kept else ''
        changes.append((match.start(), match.end(), r'\includegraphics' + option_text + '{' + str(placeholder) + '}'))
        line = source.count('\n', 0, match.start()) + 1
        notes.append(f'{tex_file.relative_to(root)}, line {line}: figure not found: {name}. A placeholder was inserted; check the file path and name.')
    for start, end, replacement in reversed(changes):
        source = source[:start] + replacement + source[end:]
    return source, notes


def prepare_svg_figures(source, tex_file, main_dir, root, cache):
    """Resolve SVG commands in the temporary project and render them for Word."""
    pattern = re.compile(r'\\(includesvg|includegraphics)\*?\s*(\[[^\]]*\])?\s*\{([^{}]+)\}')
    visible = re.sub(r'(?<!\\)%[^\n]*', lambda m: ' ' * len(m.group()), source)
    # Do not interpret examples as figures.
    protected = [m.span() for m in re.finditer(r'\\begin\s*\{(verbatim\*?|lstlisting|minted)\}.*?\\end\s*\{\1\}', visible, re.DOTALL)]
    protected += [m.span() for m in re.finditer(r'\\verb\*?(?P<d>[^A-Za-z\s])[^\n]*?(?P=d)', visible)]
    changes, notes = [], []
    for match in pattern.finditer(visible):
        if any(a <= match.start() < b for a, b in protected):
            continue
        command, options, name = match.groups()
        name = name.strip()
        if '\\' in name or not name or Path(name).is_absolute():
            continue
        # Preserve normal includegraphics handling; only process an explicitly
        # named SVG or an extensionless path when no normal image exists.
        if command == 'includegraphics' and Path(name).suffix.lower() not in ('', '.svg'):
            continue
        dirs = list(dict.fromkeys([main_dir, tex_file.parent, root]))
        if command == 'includegraphics' and not Path(name).suffix:
            if any((d / (name + ext)).is_file() for d in dirs for ext in ('.png', '.jpg', '.jpeg', '.pdf', '.eps')):
                continue
        svg_name = name if name.lower().endswith('.svg') else name + '.svg'
        candidates = [(d / svg_name).resolve() for d in dirs]
        svg = next((p for p in candidates if p.is_relative_to(root) and p.is_file()), None)
        if svg is None:
            if command == 'includesvg' or name.lower().endswith('.svg'):
                notes.append(f'{tex_file.relative_to(root)}: SVG figure not found: {name}')
            continue
        if svg not in cache:
            inkscape = shutil.which('inkscape')
            if not inkscape:
                raise ValueError('SVG figures require Inkscape on the server. Install Inkscape and restart the app.')
            output_dir = root / '_word_svg_rendered'
            output_dir.mkdir(exist_ok=True)
            target = output_dir / f'figure_{len(cache) + 1}.png'
            try:
                result = subprocess.run([inkscape, str(svg), '--export-type=png', '--export-dpi=300', '--export-filename=' + str(target)], capture_output=True, text=True, timeout=120)
            except subprocess.TimeoutExpired as exc:
                raise ValueError(f'SVG rendering timed out: {svg.relative_to(root)}') from exc
            if result.returncode or not target.is_file() or target.stat().st_size == 0:
                raise ValueError(f'Could not render SVG {svg.relative_to(root)}: ' + (result.stderr or result.stdout or 'No PNG was created.').strip()[-1000:])
            cache[svg] = target
        # SVG-package-only options are not graphicx options. Keep common sizing
        # settings and report anything that needs review.
        kept = []
        if options:
            for option in options[1:-1].split(','):
                option = option.strip()
                if re.match(r'^(?:width|height|keepaspectratio)\s*(?:=|$)', option):
                    kept.append(option)
                elif option:
                    notes.append(f'{tex_file.relative_to(root)}: SVG option {option!r} was not applied to {name}; check the Word figure.')
        option_text = '[' + ','.join(kept) + ']' if kept else ''
        image_path = cache[svg].relative_to(root).as_posix()
        changes.append((match.start(), match.end(), r'\includegraphics' + option_text + '{' + str(root / image_path) + '}'))
    for start, end, replacement in reversed(changes):
        source = source[:start] + replacement + source[end:]
    return source, notes


def recover_pandoc_compressed_figures(cmd, main, root, svg_cache):
    """Retry a zlib failure, preserving available figures whenever possible."""
    pattern = re.compile(r'\\(?:includegraphics|includesvg)\*?\s*(?:\[[^\]]*\])?\s*\{([^{}]+)\}')
    originals, occurrences = {}, []
    for tex in root.rglob('*.tex'):
        source = tex.read_text(encoding='utf-8', errors='replace')
        originals[tex] = source
        visible = re.sub(r'(?<!\\)%[^\n]*', lambda m: ' ' * len(m.group()), source)
        protected = [m.span() for m in re.finditer(r'\\begin\s*\{(verbatim\*?|lstlisting|minted)\}.*?\\end\s*\{\1\}', visible, re.DOTALL)]
        protected += [m.span() for m in re.finditer(r'\\verb\*?(?P<d>[^A-Za-z\s])[^\n]*?(?P=d)', visible)]
        for match in pattern.finditer(visible):
            if not any(a <= match.start() < b for a, b in protected):
                occurrences.append((tex, match.start(), match.end(), match.group(1).strip()))
    if not occurrences:
        return None, []
    sources = {str(p): str(svg.relative_to(root)) for svg, p in svg_cache.items()}
    def display(name):
        if name in sources:
            return sources[name]
        path = Path(name)
        if path.is_absolute() and path.is_relative_to(root):
            return str(path.relative_to(root))
        return name
    def write_subset(omitted):
        for tex, source in originals.items():
            changes = [(start, end) for f, start, end, name in occurrences if f == tex and name in omitted]
            for start, end in reversed(changes):
                source = source[:start] + r'\textbf{[Figure unavailable; see conversion notes]}' + source[end:]
            tex.write_text(source, encoding='utf-8')
    def rerun():
        try:
            return subprocess.run(cmd, cwd=main.parent, capture_output=True, text=True, timeout=90)
        except subprocess.TimeoutExpired:
            return None
    # Run a small independent Pandoc conversion for each image. This avoids
    # discarding figures that do not cause the compressed-data failure.
    names = list(dict.fromkeys(name for _, _, _, name in occurrences))
    broken = set()
    if len(names) <= 100:
        probe = root / '_image_probe.docx'
        deadline = time.monotonic() + 25
        for name in names:
            if time.monotonic() >= deadline:
                break
            if not name or '\\' in name or '{' in name or '}' in name:
                continue
            latex = r'\documentclass{article}' + '\n' + r'\usepackage{graphicx}' + '\n' + r'\begin{document}' + '\n' + r'\includegraphics{' + name + '}' + '\n' + r'\end{document}'
            try:
                check = subprocess.run([cmd[0], '-f', 'latex', '-t', 'docx', '-o', str(probe), '--resource-path', f'{main.parent}:{root}'], input=latex, cwd=main.parent, capture_output=True, text=True, timeout=8)
            except subprocess.TimeoutExpired:
                continue
            if check.returncode and 'Codec.Compression.Zlib' in check.stderr:
                broken.add(name)
    if broken:
        write_subset(broken)
        result = rerun()
        if result and result.returncode == 0:
            notes = ['Pandoc could not decode compressed figure data. Visible placeholders were inserted for these figures:']
            return result, notes + [display(name) for name in names if name in broken]
    # Some Pandoc failures only appear with the complete document, so a probe
    # may not identify the responsible figure. Preserve text and captions, and
    # clearly report that all figure references were replaced in this retry.
    write_subset(set(names))
    result = rerun()
    if result and result.returncode == 0:
        notes = ['Pandoc reported a compressed-data error and the affected figure could not be isolated. All figure references were replaced with visible placeholders; restore figures in Word or correct the project and retry.']
        return result, notes + [display(name) for name in names]
    for tex, source in originals.items():
        tex.write_text(source, encoding='utf-8')
    return None, []


def convert(name, data, main_path='', citeproc=True):
    if len(data) > MAX_UPLOAD:
        raise ValueError('The upload must be no larger than 50 MB.')
    pandoc = get_pandoc_for_word_export()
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
        original_source = main.read_text(encoding='utf-8', errors='replace')
        is_clemson = bool(re.search(r'\\documentclass(?:\[[^]]*\])?\s*\{ClemsonThesis\}', original_source))
        # ClemsonThesis defines these wrappers in its class; Pandoc does not load classes.
        if re.search(r'\\documentclass(?:\[[^]]*\])?\s*\{ClemsonThesis\}', main.read_text(encoding='utf-8', errors='replace')):
            for tex_file in root.rglob('*.tex'):
                tex_file.write_text(normalize_clemson(tex_file.read_text(encoding='utf-8', errors='replace')), encoding='utf-8')
        # Pandoc otherwise loses the distinction between equation and equation*.
        counter = [0]
        conversion_notes = []
        svg_cache = {}
        for tex_file in root.rglob('*.tex'):
            tex_source = tex_file.read_text(encoding='utf-8', errors='replace')
            tex_source, missing_notes = replace_missing_figures(tex_source, tex_file, main.parent, root)
            conversion_notes.extend(missing_notes)
            tex_source, svg_notes = prepare_svg_figures(tex_source, tex_file, main.parent, root, svg_cache)
            conversion_notes.extend(svg_notes)
            tex_source, malformed_notes = preserve_malformed_citations(tex_source, tex_file.relative_to(root))
            conversion_notes.extend(malformed_notes)
            uncommented = re.sub(r'(?<!\\)%[^\n]*', '', tex_source)
            if re.search(r'\\begin\s*\{(?:alignat|gather|multline|flalign)\}', uncommented):
                conversion_notes.append(f'{tex_file.relative_to(root)}: multi-line equation row numbering requires manual review.')
            if re.search(r'\\(?:tag|numberwithin|counterwithin|setcounter)\b', uncommented):
                conversion_notes.append(f'{tex_file.relative_to(root)}: custom equation or counter numbering requires manual review.')
            if re.search(r'\\(?:cref|Cref|crefrange|Cref[rm]ange)\b', uncommented):
                conversion_notes.append(f'{tex_file.relative_to(root)}: cleveref commands may need manual review in Word.')
            tex_source, roman_notes = normalize_legacy_math_roman(tex_source, tex_file.relative_to(root))
            conversion_notes.extend(roman_notes)
            tex_source, math_format_notes = normalize_simple_equation_formatting(tex_source, tex_file.relative_to(root))
            conversion_notes.extend(math_format_notes)
            tex_source, align_warnings = normalize_align_environments(tex_source)
            conversion_notes.extend(f'{tex_file.relative_to(root)}: {warning}.' for warning in align_warnings)
            tex_file.write_text(mark_numbered_equations(tex_source, counter), encoding='utf-8')
        chaptered = bool(re.search(r'\\documentclass(?:\[[^]]*\])?\s*\{(?:book|report|ClemsonThesis)\}', original_source))
        output = root / 'output.docx'
        cmd = [pandoc, str(main), '-f', 'latex', '-t', 'docx', '-o', str(output), '--resource-path', f'{main.parent}:{root}',
               '--lua-filter', str(Path(__file__).resolve().with_name('crossrefs.lua')),
               '-M', 'word-chapter-numbering:' + ('true' if chaptered else 'false')]
        if citeproc:
            cmd.extend(['--citeproc', '-M', 'link-citations=true'])
        try:
            result = subprocess.run(cmd, cwd=main.parent, capture_output=True, text=True, timeout=90)
        except subprocess.TimeoutExpired as exc:
            raise ValueError('Conversion timed out after 90 seconds.') from exc
        if result.returncode and 'Codec.Compression.Zlib' in result.stderr:
            recovered, recovery_notes = recover_pandoc_compressed_figures(cmd, main, root, svg_cache)
            if recovered:
                result = recovered
                conversion_notes.extend(recovery_notes)
        if result.returncode:
            raise ValueError('Conversion failed. Last Pandoc diagnostics:\n' + (result.stderr.strip() or 'Check the LaTeX source.')[-6000:])
        if re.search(r'Could not load include file', result.stderr, re.IGNORECASE):
            raise ValueError('A referenced section file is missing. Upload the complete LaTeX project as a ZIP, including all files used by input and include. Pandoc reported: ' + result.stderr.strip()[:2000])
        converted = output.read_bytes()
        if is_clemson:
            converted = clemson_front_page(converted, original_source)
            converted = clemson_caption_lists(converted)
            converted = add_table_of_contents(converted)
        return converted, '\n'.join(filter(None, [result.stderr.strip(), *conversion_notes]))



def repair_word_heading_links(latex_source):
    """Reconnect missing Word links when their text uniquely matches a heading.

    Only change a target when it is missing and the visible text matches one
    existing LaTeX heading exactly after simple formatting normalization.
    Ambiguous or otherwise unrecognized links remain untouched.
    """
    import unicodedata

    def braced(start):
        if start >= len(latex_source) or latex_source[start] != '{':
            return None
        depth, i = 1, start + 1
        while i < len(latex_source):
            if latex_source[i] == '\\' and i + 1 < len(latex_source):
                i += 2
                continue
            if latex_source[i] == '{':
                depth += 1
            elif latex_source[i] == '}':
                depth -= 1
                if not depth:
                    return latex_source[start + 1:i], i + 1
            i += 1
        return None

    def key(value):
        # Preserve text inside common formatting commands; reject unknown
        # commands so that a partial match cannot send a reader to a wrong page.
        value = re.sub(r'\\(?:textbf|textit|texttt|textsf|textsc|emph|mbox|underline)\s*', '', value)
        value = re.sub(r'\\(?:protect|ignorespaces)\b', '', value)
        value = re.sub(r'\\([&%_#$])', r'\1', value)
        if '\\' in value or '$' in value:
            return None
        value = unicodedata.normalize('NFKC', value).casefold()
        return ' '.join(''.join(c if c.isalnum() else ' ' for c in value).split()) or None

    labels = set(re.findall(r'\\label\s*\{([^{}]+)\}', latex_source))
    headings = {}
    header = re.compile(r'\\(?:part|chapter|section|subsection|subsubsection|paragraph|subparagraph)\*?\s*\{')
    for match in header.finditer(latex_source):
        title = braced(match.end() - 1)
        if not title:
            continue
        after = re.match(r'\s*\\label\s*\{([^{}]+)\}', latex_source[title[1]:])
        normalized = key(title[0])
        if after and normalized:
            headings.setdefault(normalized, set()).add(after.group(1))

    replacements = []
    link_pattern = re.compile(r'\\hyperref\[([^\]]+)\]\s*\{')
    for match in link_pattern.finditer(latex_source):
        old_target = match.group(1)
        if old_target in labels:
            continue
        body = braced(match.end() - 1)
        if not body:
            continue
        normalized = key(body[0])
        matches = headings.get(normalized, set()) if normalized else set()
        if len(matches) == 1:
            replacement = next(iter(matches))
            replacements.append((match.start(1), match.end(1), replacement))
    for start, end, replacement in reversed(replacements):
        latex_source = latex_source[:start] + replacement + latex_source[end:]
    return latex_source, len(replacements)


def summarize_latex_failure(output):
    """Return the actual TeX error and line context instead of only warnings."""
    lines = output.splitlines()
    fatal = [i for i, line in enumerate(lines) if re.match(r'^!\s', line)]
    if fatal:
        snippets = []
        for index in fatal[:3]:
            snippets.extend(lines[max(0, index - 2):min(len(lines), index + 9)])
        return '\n'.join(snippets)[:7000]
    # For setup failures such as a missing XeLaTeX format, preserve the end.
    return output.strip()[-7000:] or 'The LaTeX compiler returned a nonzero exit code without diagnostic output.'


def unresolved_hyperref_notes(output):
    """Summarize missing link targets after the last compilation pass."""
    targets = list(dict.fromkeys(re.findall(
        r'LaTeX Warning:\s*Hyper reference\s*[`\u2018]([^\u0027\u2019]+)[\u0027\u2019]\s*.*?undefined',
        output, flags=re.DOTALL)))
    if not targets:
        return ''
    sample = ', '.join(targets[:8])
    extra = f' and {len(targets)-8} more' if len(targets) > 8 else ''
    return (f'Word-to-LaTeX conversion contains {len(targets)} unresolved internal link target(s): '
            f'{sample}{extra}. Their displayed text remains, but these links may not work in the PDF. '
            'These warnings do not by themselves stop PDF compilation.')


def improve_word_math_rendering(latex_text):
    """Provide a text-mode fallback for math glyphs in Pandoc's Word export.

    Word sometimes stores mathematical symbols as Unicode text rather than
    equations. Latin Modern Roman lacks some of these glyphs, but Latin Modern
    Math contains them. Unicode subscripts are rendered as math subscripts.
    For unicode-math, use its symbolic bold alphabet instead of text-font bold.
    """
    if r'\usepackage{unicode-math}' not in latex_text or r'\begin{document}' not in latex_text:
        return latex_text, ''
    subscripts = '₀₁₂₃₄₅₆₇₈₉'
    operators = '≈≤≥≠⋅∼∇∞∈∉∑∏√∂∫'
    chars = sorted({c for c in latex_text if 0x1D400 <= ord(c) <= 0x1D7FF
                    or 0x03B1 <= ord(c) <= 0x03C9
                    or c in operators or c in subscripts}, key=ord)
    definitions = []
    if chars:
        definitions = [r'\usepackage{newunicodechar}',
                       r'\newfontfamily\wordmathfallback{Latin Modern Math}']
        for char in chars:
            if char in subscripts:
                replacement = r'\ensuremath{{}_' + str(subscripts.index(char)) + '}'
            else:
                code = f'{ord(char):X}'
                replacement = (r'\ifmmode\text{\wordmathfallback\symbol{"' + code
                               + r'}}\else{\wordmathfallback\symbol{"' + code + r'}}\fi')
            definitions.append(r'\newunicodechar{' + char + '}{' + replacement + '}')
    if definitions:
        latex_text = latex_text.replace(r'\begin{document}', '\n'.join(definitions) + '\n' + r'\begin{document}', 1)
    # Pandoc may encode Word's bold Greek as \mathbf{\varepsilon}. With
    # unicode-math, the text-font version of \mathbf can drop those glyphs.
    if r'\mathbf' in latex_text:
        latex_text = latex_text.replace(r'\begin{document}', r'\begin{document}' + '\n' + r'\let\mathbf\symbf', 1)
    return latex_text, ('Added mathematical-symbol font handling; check the resulting equations and formatting.' if chars else '')


def convert_word_metafiles(root, latex_text):
    """Convert extracted EMF/WMF figures to vector PDFs for XeLaTeX.

    Returns the updated LaTeX, a note, and a blocking PDF-conversion error.
    Source metafiles remain in the downloadable project for reference.
    """
    from concurrent.futures import ThreadPoolExecutor

    pattern = re.compile(r'(\\includegraphics(?:\[[^\]]*\])?\{)([^{}]+\.(?:emf|wmf))(\})', re.IGNORECASE)
    names = list(dict.fromkeys(match.group(2) for match in pattern.finditer(latex_text)))
    if not names:
        return latex_text, '', ''
    inkscape = shutil.which('inkscape')
    if not inkscape:
        return latex_text, '', ('The document contains EMF/WMF figures that XeLaTeX cannot read. '
                                 'Install Inkscape on the server to convert them to PDF. '
                                 'The original LaTeX project remains available.')
    root = root.resolve()
    jobs = []
    errors = []
    for name in names:
        source = (root / name).resolve()
        if not source.is_relative_to(root) or not source.is_file():
            errors.append(f'{name}: figure not found in the extracted project')
            continue
        target = source.with_name(source.name + '.pdf')
        if target.exists():
            errors.append(f'{name}: converted-file name already exists')
            continue
        jobs.append((name, source, target))

    def export(job):
        name, source, target = job
        try:
            result = subprocess.run([inkscape, str(source), '--export-filename=' + str(target)],
                                    cwd=root, capture_output=True, text=True, timeout=180)
            if result.returncode or not target.is_file() or target.stat().st_size == 0:
                detail = (result.stderr or result.stdout or 'No PDF generated').strip()[-500:]
                return name, None, detail
            with target.open('rb') as pdf:
                if pdf.read(5) != b'%PDF-':
                    return name, None, 'Converted file is not a PDF'
            return name, name + '.pdf', None
        except (OSError, subprocess.TimeoutExpired) as exc:
            return name, None, str(exc) or 'Figure conversion timed out'

    with ThreadPoolExecutor(max_workers=2) as executor:
        outcomes = list(executor.map(export, jobs))
    converted = {name: target for name, target, error in outcomes if not error}
    errors.extend(f'{name}: {error}' for name, _, error in outcomes if error)
    latex_text = pattern.sub(lambda m: m.group(1) + converted.get(m.group(2), m.group(2)) + m.group(3), latex_text)
    note = (f'Converted {len(converted)} EMF/WMF figure(s) to vector PDF for LaTeX; '
            'original files are retained in the project ZIP.') if converted else ''
    if errors:
        details = '\n'.join(errors[:10])
        if len(errors) > 10:
            details += f'\n... and {len(errors) - 10} more.'
        return latex_text, note, (f'Could not convert {len(errors)} EMF/WMF figure(s); '
                                  'PDF compilation was not attempted. Check the figures:\n' + details)
    return latex_text, note, ''


def convert_word_to_latex(name, data):
    if len(data) > MAX_WORD_UPLOAD:
        raise ValueError(f'The Word file is {len(data) / 1024**2:.1f} MiB; the upload limit is 200 MiB.')
    if not zipfile.is_zipfile(io.BytesIO(data)):
        raise ValueError('Please upload a valid .docx file.')
    pandoc = get_pandoc_for_word_export()
    if not shutil.which('xelatex'):
        raise ValueError('XeLaTeX must be installed on the server.')
    with zipfile.ZipFile(io.BytesIO(data)) as document:
        entries = document.infolist()
        expanded_size = sum(item.file_size for item in entries)
        if len(entries) > MAX_WORD_ENTRIES:
            raise ValueError(f'The Word file contains {len(entries):,} entries; the limit is {MAX_WORD_ENTRIES:,}.')
        if expanded_size > MAX_WORD_EXPANDED:
            raise ValueError(f'The Word file expands to {expanded_size / 1024**2:.1f} MiB; the limit is {MAX_WORD_EXPANDED / 1024**2:.0f} MiB.')
        if 'word/document.xml' not in document.namelist():
            raise ValueError('This does not appear to be a Word document.')
    with tempfile.TemporaryDirectory() as temp:
        root = Path(temp)
        (root / 'input.docx').write_bytes(data)
        cmd = [pandoc, 'input.docx', '--from=docx', '--to=latex', '--standalone', '--extract-media=assets', '--output=manuscript.tex']
        try:
            p = subprocess.run(cmd, cwd=root, capture_output=True, text=True, timeout=300)
        except subprocess.TimeoutExpired as exc:
            raise ValueError('DOCX conversion timed out after 300 seconds.') from exc
        if p.returncode:
            raise ValueError('Could not convert the Word file: ' + (p.stderr or 'Unknown error')[-4000:])
        latex_path = root / 'manuscript.tex'
        latex_text = latex_path.read_text(encoding='utf-8')
        latex_text, repaired_links = repair_word_heading_links(latex_text)
        latex_text, math_note = improve_word_math_rendering(latex_text)
        latex_text, image_note, error = convert_word_metafiles(root, latex_text)
        latex_path.write_text(latex_text, encoding='utf-8')
        latex = latex_text.encode('utf-8')
        repair_note = (f'Reconnected {repaired_links} internal Word link(s) to uniquely matching headings.'
                       if repaired_links else '')
        warnings = '\n'.join(filter(None, [p.stderr.strip(), repair_note, image_note, math_note]))
        pdf = None
        compiler_logs = []
        last_output = ''
        try:
            pdf_cmd = ['xelatex', '-no-shell-escape', '-interaction=nonstopmode', '-halt-on-error', 'manuscript.tex']
            for pass_number in (range(1, 3) if not error else []):
                result = subprocess.run(pdf_cmd, cwd=root, capture_output=True, text=True, timeout=300)
                last_output = '\n'.join(filter(None, [result.stdout, result.stderr]))
                compiler_logs.append((f'conversion_logs/xelatex-pass-{pass_number}.txt', last_output))
                if result.returncode:
                    error = ('PDF compilation failed. The compiler reported:\n'
                             + summarize_latex_failure(last_output)
                             + '\n\nThe full compiler transcript is included in the LaTeX project ZIP.')
                    break
            if not error and (root / 'manuscript.pdf').exists():
                pdf = (root / 'manuscript.pdf').read_bytes()
            elif not error:
                error = 'PDF compilation ended without producing a PDF. Check the compiler transcript in the project ZIP.'
        except subprocess.TimeoutExpired as exc:
            details = exc.stdout or ''
            if isinstance(details, bytes):
                details = details.decode('utf-8', errors='replace')
            compiler_logs.append(('conversion_logs/xelatex-timeout.txt', details))
            error = 'PDF compilation timed out after 300 seconds. The available compiler transcript is included in the project ZIP.'
        link_notes = unresolved_hyperref_notes(last_output)
        warnings = '\n'.join(filter(None, [warnings, link_notes]))
        package = io.BytesIO()
        with zipfile.ZipFile(package, 'w', zipfile.ZIP_DEFLATED) as archive:
            archive.writestr('manuscript.tex', latex)
            assets = root / 'assets'
            if assets.exists():
                for path in assets.rglob('*'):
                    if path.is_file(): archive.write(path, path.relative_to(root).as_posix())
            for filename, transcript in compiler_logs:
                archive.writestr(filename, transcript)
            log_path = root / 'manuscript.log'
            if log_path.exists():
                archive.write(log_path, 'conversion_logs/manuscript.log')
        return latex, package.getvalue(), pdf, warnings, error

def compile_overleaf_zip(data, main_path, engine):
    """Compile an exported Overleaf ZIP in an isolated temporary directory."""
    if len(data) > MAX_UPLOAD:
        raise ValueError('The ZIP must be no larger than 50 MB.')
    latexmk = shutil.which('latexmk')
    if not latexmk:
        raise ValueError('The server needs latexmk and a TeX distribution to compile projects.')
    engines = {'XeLaTeX': '-xelatex', 'pdfLaTeX': '-pdf', 'LuaLaTeX': '-lualatex'}
    if engine not in engines:
        raise ValueError('Select a supported LaTeX compiler.')
    with tempfile.TemporaryDirectory() as temp:
        root = Path(temp).resolve()
        with zipfile.ZipFile(io.BytesIO(data)) as archive:
            items = archive.infolist()
            if len(items) > 2000 or sum(i.file_size for i in items) > MAX_EXPANDED:
                raise ValueError('The ZIP exceeds 2,000 files or 200 MB uncompressed.')
            for item in items:
                path = PurePosixPath(item.filename.replace('\\', '/'))
                if path.is_absolute() or '..' in path.parts or (item.external_attr >> 16) & 0o170000 == 0o120000:
                    raise ValueError('The ZIP contains an unsafe path or symbolic link.')
            archive.extractall(root)
        main = (root / main_path).resolve()
        if not main.is_relative_to(root) or not main.is_file() or main.suffix.lower() != '.tex':
            raise ValueError('Select a main .tex file from the ZIP.')

        # Render SVGs ourselves, so the compiler need not run shell commands.
        # All edits and generated figures stay in this temporary project copy.
        svg_cache, notes = {}, []
        svg_output_dir = Path(tempfile.mkdtemp(prefix='_pdf_svg_', dir=root))
        pattern = re.compile(r'\\includesvg\*?\s*(\[[^\]]*\])?\s*\{([^{}]+)\}')
        for tex in root.rglob('*.tex'):
            source = tex.read_text(encoding='utf-8', errors='replace')
            visible = re.sub(r'(?<!\\)%[^\n]*', lambda m: ' ' * len(m.group()), source)
            protected = [m.span() for m in re.finditer(r'\\begin\s*\{(verbatim\*?|lstlisting|minted)\}.*?\\end\s*\{\1\}', visible, re.DOTALL)]
            protected += [m.span() for m in re.finditer(r'\\verb\*?(?P<d>[^A-Za-z\s])[^\n]*?(?P=d)', visible)]
            changes = []
            for match in pattern.finditer(visible):
                if any(a <= match.start() < b for a, b in protected):
                    continue
                options, name = match.groups()
                name = name.strip()
                if not name or '\\' in name or Path(name).is_absolute():
                    notes.append(f'{tex.relative_to(root)}: could not pre-render SVG reference {name!r}; check the compiler log.')
                    continue
                svg_name = name if name.lower().endswith('.svg') else name + '.svg'
                candidates = [(directory / svg_name).resolve() for directory in (main.parent, tex.parent, root)]
                svg = next((p for p in candidates if p.is_relative_to(root) and p.is_file()), None)
                if svg is None:
                    notes.append(f'{tex.relative_to(root)}: SVG figure not found: {name}.')
                    continue
                if svg not in svg_cache:
                    inkscape = shutil.which('inkscape')
                    if not inkscape:
                        raise ValueError('SVG figures require Inkscape on the server.')
                    target = svg_output_dir / f'figure_{len(svg_cache) + 1}.pdf'
                    try:
                        result = subprocess.run([inkscape, str(svg), '--export-type=pdf', '--export-filename=' + str(target)], capture_output=True, text=True, timeout=120)
                    except subprocess.TimeoutExpired as exc:
                        raise ValueError(f'SVG rendering timed out: {svg.relative_to(root)}') from exc
                    if result.returncode or not target.is_file() or target.stat().st_size == 0:
                        raise ValueError(f'Could not render SVG {svg.relative_to(root)}: ' + (result.stderr or result.stdout or 'No PDF was created.')[-1000:])
                    svg_cache[svg] = target
                # Width, height and aspect ratio are common to svg and graphicx.
                kept = []
                for option in (options or '')[1:-1].split(','):
                    option = option.strip()
                    if re.match(r'^(?:width|height|keepaspectratio)\s*(?:=|$)', option):
                        kept.append(option)
                    elif option and option != 'inkscapelatex=false':
                        notes.append(f'{tex.relative_to(root)}: SVG option {option!r} was not applied to {name}; review the PDF.')
                option_text = '[' + ','.join(kept) + ']' if kept else ''
                changes.append((match.start(), match.end(), r'\includegraphics' + option_text + '{' + str(svg_cache[svg]) + '}'))
            for start, end, replacement in reversed(changes):
                source = source[:start] + replacement + source[end:]
            if changes:
                tex.write_text(source, encoding='utf-8')
        if svg_cache:
            notes.append(f'Rendered {len(svg_cache)} SVG figure(s) to PDF for compilation. SVG text is rendered by Inkscape; review it against Overleaf.')

        # Ignore uploaded build artifacts: a ZIP can contain stale PDFs or logs.
        output_dir = Path(tempfile.mkdtemp(prefix='_latex_output_', dir=root))
        cmd = [latexmk, '-norc', engines[engine], '-interaction=nonstopmode', '-halt-on-error', '-file-line-error', '-no-shell-escape', '-outdir=' + str(output_dir), './' + main.name]
        try:
            result = subprocess.run(cmd, cwd=main.parent, capture_output=True, text=True, timeout=300)
        except subprocess.TimeoutExpired as exc:
            stdout = exc.stdout or b''
            stderr = exc.stderr or b''
            if isinstance(stdout, bytes): stdout = stdout.decode('utf-8', errors='replace')
            if isinstance(stderr, bytes): stderr = stderr.decode('utf-8', errors='replace')
            return None, '\n'.join(notes), 'Compilation timed out after 300 seconds.\n' + stdout + '\n' + stderr
        transcript = result.stdout + '\n' + result.stderr
        pdf = output_dir / (main.stem + '.pdf')
        if result.returncode or not pdf.is_file():
            return None, '\n'.join(notes), transcript
        return pdf.read_bytes(), '\n'.join(notes), transcript


st.set_page_config(page_title='LaTeX to Word', page_icon='📄', layout='centered')
st.title('Document converter')
mode = st.radio('Choose a conversion', ['LaTeX → Word', 'Word → LaTeX + PDF', 'Compile Overleaf ZIP → PDF'], horizontal=True)
if mode == 'LaTeX → Word':
    st.title('LaTeX to Word')
    st.write('Convert a LaTeX manuscript into an editable Word document.')
    st.info('For a thesis, upload the complete project as a ZIP to preserve chapter folders, figures and references. You can also select multiple files if they are all in the same folder.')
    uploads = st.file_uploader('Choose a project ZIP or LaTeX files', type=['tex', 'zip', 'bib', 'png', 'jpg', 'jpeg', 'pdf', 'svg', 'eps', 'csl'], accept_multiple_files=True)
    main_path = ''
    if uploads:
        zip_files = [f for f in uploads if f.name.lower().endswith('.zip')]
        if zip_files and len(uploads) != 1:
            st.error('Upload one ZIP by itself, or select individual project files without a ZIP.')
        elif zip_files:
            try:
                with zipfile.ZipFile(io.BytesIO(zip_files[0].getvalue())) as archive:
                    tex_files = sorted(n for n in archive.namelist() if n.lower().endswith('.tex') and not n.startswith('__MACOSX/'))
                if tex_files:
                    main_path = st.selectbox('Main thesis file', ['Automatic detection'] + tex_files, help='Choose the file containing the document class and chapter includes.')
                    if main_path == 'Automatic detection':
                        main_path = ''
                else:
                    st.error('The ZIP does not contain any .tex files.')
            except zipfile.BadZipFile:
                st.error('The ZIP file is invalid.')
        else:
            tex_files = [f.name for f in uploads if f.name.lower().endswith('.tex')]
            if tex_files:
                main_path = st.selectbox('Main thesis file', tex_files, help='Choose the file containing the document class and chapter includes.')
            else:
                st.error('Include at least one .tex file.')
    citations = st.checkbox('Process citations and bibliography', value=True)
    if st.button('Convert to DOCX', type='primary', disabled=not uploads):
        try:
            if len(uploads) == 1 and uploads[0].name.lower().endswith('.zip'):
                name, source = uploads[0].name, uploads[0].getvalue()
            else:
                if any(f.name.lower().endswith('.zip') for f in uploads):
                    raise ValueError('Upload a ZIP by itself.')
                names = [f.name for f in uploads]
                if len(names) != len(set(names)):
                    raise ValueError('Two files have the same name. Upload the project as a ZIP to preserve folders.')
                if not main_path:
                    raise ValueError('Select the main .tex file.')
                buffer = io.BytesIO()
                with zipfile.ZipFile(buffer, 'w', compression=zipfile.ZIP_DEFLATED) as archive:
                    for f in uploads:
                        archive.writestr(f.name, f.getvalue())
                name, source = 'project.zip', buffer.getvalue()
            with st.spinner('Converting your document...'):
                data, notes = convert(name, source, main_path, citations)
            st.success('Conversion complete. Download your Word document below.')
            output_name = Path(main_path or uploads[0].name).stem + '.docx'
            st.download_button('Download Word document', data=data, file_name=output_name, mime='application/vnd.openxmlformats-officedocument.wordprocessingml.document')
            if notes:
                with st.expander('Conversion notes', expanded=True):
                    st.code(notes)
        except (ValueError, zipfile.BadZipFile) as exc:
            st.error(str(exc) or 'The ZIP file is invalid.')
    st.divider()
    st.caption('Supported equations are converted to editable Word equations. Custom commands, complex tables, figures, citations and formatting may require manual correction. Review the output before use.')
    st.caption('Files are processed on the machine hosting the app and temporary files are removed after conversion. Only use trusted input; this app is not hardened for untrusted public uploads.')
elif mode == 'Compile Overleaf ZIP → PDF':
    st.subheader('Compile an Overleaf project to PDF')
    st.write('Upload a ZIP downloaded from Overleaf, then select its main LaTeX file and compiler.')
    st.caption('Compilation runs on this server, not on Overleaf. Projects that require shell escape or unavailable LaTeX packages may need changes.')
    project_zip = st.file_uploader('Choose an Overleaf project ZIP', type=['zip'], key='compile_zip')
    main_file = None
    if project_zip:
        try:
            with zipfile.ZipFile(io.BytesIO(project_zip.getvalue())) as archive:
                tex_files = sorted(n for n in archive.namelist() if n.lower().endswith('.tex') and not n.startswith('__MACOSX/'))
            if tex_files:
                defaults = [i for i, n in enumerate(tex_files) if Path(n).name.lower() in ('main.tex', 'thesis.tex')]
                main_file = st.selectbox('Main LaTeX file', tex_files, index=defaults[0] if defaults else 0, key='compile_main')
            else:
                st.error('The ZIP does not contain a .tex file.')
        except zipfile.BadZipFile:
            st.error('The ZIP file is invalid.')
    compiler = st.selectbox('Compiler', ['pdfLaTeX', 'XeLaTeX', 'LuaLaTeX'], help='Choose the compiler selected in your Overleaf project settings.')
    if st.button('Compile PDF', type='primary', disabled=not main_file):
        st.session_state.pop('latex_compile_result', None)
        try:
            with st.spinner('Compiling your LaTeX project...'):
                result = compile_overleaf_zip(project_zip.getvalue(), main_file, compiler)
            project_digest = hashlib.sha256(project_zip.getvalue()).hexdigest()
            st.session_state['latex_compile_result'] = (project_digest, main_file, compiler, result)
        except (ValueError, zipfile.BadZipFile, OSError) as exc:
            st.error(str(exc) or 'The project could not be compiled.')
    compiled = st.session_state.get('latex_compile_result')
    if compiled and project_zip and compiled[0] == hashlib.sha256(project_zip.getvalue()).hexdigest() and compiled[1] == main_file and compiled[2] == compiler:
        _, selected, _, (pdf, notes, transcript) = compiled
        if pdf:
            st.success('PDF compiled successfully.')
            st.download_button('Download PDF', data=pdf, file_name=Path(selected).stem + '.pdf', mime='application/pdf')
        else:
            st.error('PDF compilation failed. Review the compiler log below.')
        if notes:
            with st.expander('Compilation notes', expanded=True): st.text(notes)
        with st.expander('Compiler log', expanded=not bool(pdf)): st.code(transcript[-30000:])
        st.download_button('Download full compiler log', data=transcript, file_name='latex_compilation.log', mime='text/plain')
else:
    st.subheader('Word to LaTeX and PDF')
    st.write('Upload a Word document to generate a LaTeX project and a PDF. Figures are included in the project ZIP.')
    st.caption('Word files: up to 200 MiB uploaded and 1 GiB uncompressed. Large documents can take several minutes to convert.')
    word_file = st.file_uploader('Choose a Word document', type=['docx'], key='word_upload')
    if st.button('Convert Word document', type='primary', disabled=word_file is None):
        st.session_state.pop('word_conversion', None)
        try:
            with st.spinner('Converting the document and compiling the PDF...'):
                result = convert_word_to_latex(word_file.name, word_file.getvalue())
            st.session_state['word_conversion'] = (word_file.name, result)
        except (ValueError, zipfile.BadZipFile) as exc:
            st.error(str(exc))
    result_state = st.session_state.get('word_conversion')
    if result_state and word_file and result_state[0] == word_file.name:
        name, (latex, project, pdf, warnings, error) = result_state
        st.success('LaTeX project created.' if not pdf else 'LaTeX project and PDF created.')
        stem = Path(name).stem
        st.download_button('Download LaTeX project ZIP', project, file_name=stem + '_latex.zip', mime='application/zip')
        st.download_button('Download LaTeX file', latex, file_name=stem + '.tex', mime='text/plain', help='For figures, also download and extract the project ZIP.')
        if pdf:
            st.download_button('Download PDF', pdf, file_name=stem + '.pdf', mime='application/pdf')
        if error:
            st.error('PDF could not be compiled. The LaTeX project is still available to download.')
            with st.expander('PDF compilation details'): st.code(error)
        if warnings:
            with st.expander('Conversion notes'): st.code(warnings)
    st.caption('Complex Word layouts, equations, citations, tracked changes, and fields may need manual editing. Check the LaTeX and PDF against your original document. Files are processed on the hosting server.')




