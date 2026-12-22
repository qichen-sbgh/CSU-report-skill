"""CSU Report 本地命令入口。标准输出始终是一条 v1 JSON 结果。"""

import argparse
import io
import json
import sys
from pathlib import Path
from tempfile import NamedTemporaryFile
from zipfile import BadZipFile

from run_report import run_script


def read_fields(data):
    fields = json.loads(data)
    if not isinstance(fields, dict) or any(
        value is not None and not isinstance(value, str) for value in fields.values()
    ):
        raise ValueError('Cover fields must be a JSON object of strings or nulls.')
    return fields


def save_document(doc, output, *, replace=False):
    output = output.absolute()
    if output.suffix.lower() != '.docx':
        raise ValueError('Expected a .docx output file.')
    data = io.BytesIO()
    doc.save(data)
    output.parent.mkdir(parents=True, exist_ok=True)
    if replace:
        with NamedTemporaryFile(dir=output.parent, suffix='.docx', delete=False) as stream:
            temporary = Path(stream.name)
        try:
            temporary.write_bytes(data.getbuffer())
            temporary.replace(output)
        finally:
            if temporary.exists():
                temporary.unlink()
    else:
        with output.open('xb') as stream:
            stream.write(data.getbuffer())
    return [str(output)]


def run_command(args):
    if args.command == 'generate':
        if not args.script.is_file():
            return {'error': 'SCRIPT_MISSING'}
        result = run_script(str(args.script), str(args.output_dir.resolve()))
        if not result['success']:
            return {'error': 'TIMEOUT' if result['returncode'] == -2 else 'GENERATION_FAILED'}
        if not result['output_files']:
            return {'error': 'NO_OUTPUT'}
        return {'files': result['output_files']}

    skill = Path(__file__).resolve().parents[1]
    if args.command == 'example':
        sys.path.insert(0, str(skill / 'examples'))
        from branded_experiment_report import EXAMPLE_FILENAME, build_example

        return {'files': save_document(build_example(), args.output_dir / EXAMPLE_FILENAME)}

    sys.path.insert(0, str(skill / 'templates'))
    from script_template import CoverLayoutError, create_cover_document, fill_cover_fields

    try:
        fields = read_fields(sys.stdin.read()) if args.fields_stdin else {}
        if args.fields:
            fields.update(read_fields(args.fields.read_text(encoding='utf-8-sig')))
    except (OSError, ValueError):
        return {'error': 'INVALID_FIELDS'}
    try:
        if args.command == 'fill':
            from docx import Document
            from docx.opc.exceptions import PackageNotFoundError

            if not args.document.is_file():
                return {'error': 'DOCUMENT_MISSING'}
            if not fields:
                return {'error': 'INVALID_FIELDS'}
            try:
                doc = Document(str(args.document))
            except (BadZipFile, PackageNotFoundError, KeyError, ValueError):
                return {'error': 'COVER_LAYOUT'}
            fill_cover_fields(doc, fields)
            return {'files': save_document(doc, args.output or args.document, replace=args.output is None)}
        doc = create_cover_document(fields)
    except CoverLayoutError:
        return {'error': 'COVER_LAYOUT'}
    except ValueError:
        return {'error': 'INVALID_FIELDS'}
    return {'files': save_document(doc, args.output)}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    commands = parser.add_subparsers(dest='command', required=True)
    example = commands.add_parser('example')
    example.add_argument('--output-dir', type=Path, default=Path.cwd())
    cover = commands.add_parser('cover')
    cover.add_argument('--fields', type=Path)
    cover.add_argument('--fields-stdin', action='store_true', help=argparse.SUPPRESS)
    cover.add_argument('--output', type=Path, required=True)
    fill = commands.add_parser('fill')
    fill.add_argument('document', type=Path)
    fill.add_argument('--fields', type=Path)
    fill.add_argument('--fields-stdin', action='store_true', help=argparse.SUPPRESS)
    fill.add_argument('--output', type=Path)
    generate = commands.add_parser('generate')
    generate.add_argument('script', type=Path)
    generate.add_argument('--output-dir', type=Path, default=Path.cwd())
    args = parser.parse_args()

    try:
        result = run_command(args)
    except ModuleNotFoundError:
        result = {'error': 'DEPENDENCIES_MISSING'}
    except FileExistsError:
        result = {'error': 'OUTPUT_EXISTS'}
    except FileNotFoundError:
        result = {'error': 'RESOURCE_MISSING'}
    except (OSError, ValueError):
        result = {'error': 'GENERATION_FAILED'}
    ok = 'files' in result
    print(json.dumps({'schema_version': 1, 'ok': ok, **result}))
    return 0 if ok else 1


if __name__ == '__main__':
    sys.exit(main())
