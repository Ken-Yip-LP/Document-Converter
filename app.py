from flask import Flask, render_template, request, send_file, jsonify
import os
import zipfile
import tempfile
from lxml import etree

app = Flask(__name__)

W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
W = f'{{{W_NS}}}'


def _remove_elements(root, tag):
    for elem in root.findall(f'.//{W}{tag}'):
        parent = elem.getparent()
        if parent is not None:
            parent.remove(elem)


def _unwrap_elements(root, tag):
    changed = True
    while changed:
        changed = False
        for elem in root.findall(f'.//{W}{tag}'):
            parent = elem.getparent()
            if parent is None:
                continue
            idx = list(parent).index(elem)
            for child in list(elem):
                parent.insert(idx, child)
                idx += 1
            parent.remove(elem)
            changed = True


def process_document_xml(xml_bytes):
    root = etree.fromstring(xml_bytes)

    # Accept deletions: remove entirely
    for tag in ['del', 'moveFrom', 'moveFromRangeStart', 'moveFromRangeEnd']:
        _remove_elements(root, tag)

    # Accept insertions: unwrap and keep children
    for tag in ['ins', 'moveTo']:
        _unwrap_elements(root, tag)

    # Clean up move range markers
    for tag in ['moveToRangeStart', 'moveToRangeEnd']:
        _remove_elements(root, tag)

    # Accept property changes
    for tag in ['rPrChange', 'pPrChange', 'sectPrChange', 'tblPrChange',
                'trPrChange', 'tcPrChange', 'tblGridChange']:
        _remove_elements(root, tag)

    # Remove comment markers from document body
    for tag in ['commentRangeStart', 'commentRangeEnd', 'commentReference']:
        _remove_elements(root, tag)

    return etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True)


def make_empty_xml(root_tag, namespace, prefix='w'):
    return (
        f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<{prefix}:{root_tag} xmlns:{prefix}="{namespace}"></{prefix}:{root_tag}>'
    ).encode('utf-8')


def process_docx(input_path):
    out_fd, out_path = tempfile.mkstemp(suffix='.docx')
    os.close(out_fd)

    with tempfile.TemporaryDirectory() as tmpdir:
        with zipfile.ZipFile(input_path, 'r') as z:
            z.extractall(tmpdir)

        word_dir = os.path.join(tmpdir, 'word')

        doc_xml_path = os.path.join(word_dir, 'document.xml')
        if os.path.exists(doc_xml_path):
            with open(doc_xml_path, 'rb') as f:
                xml_bytes = f.read()
            with open(doc_xml_path, 'wb') as f:
                f.write(process_document_xml(xml_bytes))

        # Empty comments files
        comment_file_defs = {
            'comments.xml': ('comments', W_NS, 'w'),
            'commentsExtended.xml': (
                'commentsEx',
                'http://schemas.microsoft.com/office/word/2012/wordml',
                'w15',
            ),
            'commentsIds.xml': (
                'commentsIds',
                'http://schemas.microsoft.com/office/word/2016/wordml/cid',
                'w16cid',
            ),
        }
        for fname, (root_tag, ns, prefix) in comment_file_defs.items():
            path = os.path.join(word_dir, fname)
            if os.path.exists(path):
                with open(path, 'wb') as f:
                    f.write(make_empty_xml(root_tag, ns, prefix))

        with zipfile.ZipFile(out_path, 'w', zipfile.ZIP_DEFLATED) as zout:
            for dirpath, _, filenames in os.walk(tmpdir):
                for filename in filenames:
                    file_path = os.path.join(dirpath, filename)
                    arcname = os.path.relpath(file_path, tmpdir).replace('\\', '/')
                    zout.write(file_path, arcname)

    return out_path


def convert_to_pdf(docx_path):
    out_fd, out_path = tempfile.mkstemp(suffix='.pdf')
    os.close(out_fd)
    try:
        from docx2pdf import convert
        convert(docx_path, out_path)
        return out_path
    except Exception as e:
        raise RuntimeError(
            f"PDF conversion failed: {e}. Ensure Microsoft Word is installed."
        )


@app.route('/')
def index():
    return render_template('index.html')


@app.route('/process', methods=['POST'])
def process():
    if 'file' not in request.files:
        return jsonify({'error': 'No file provided'}), 400

    file = request.files['file']
    if not file.filename.lower().endswith('.docx'):
        return jsonify({'error': 'Only .docx files are supported'}), 400

    upload_fd, upload_path = tempfile.mkstemp(suffix='.docx')
    os.close(upload_fd)
    file.save(upload_path)

    processed_docx = None
    pdf_path = None
    try:
        processed_docx = process_docx(upload_path)
        pdf_path = convert_to_pdf(processed_docx)
        original_name = os.path.splitext(file.filename)[0]
        return send_file(
            pdf_path,
            as_attachment=True,
            download_name=f'{original_name}_final.pdf',
            mimetype='application/pdf',
        )
    except Exception as e:
        return jsonify({'error': str(e)}), 500
    finally:
        try:
            os.unlink(upload_path)
        except OSError:
            pass
        if processed_docx:
            try:
                os.unlink(processed_docx)
            except OSError:
                pass


if __name__ == '__main__':
    app.run(debug=True, port=5000)
