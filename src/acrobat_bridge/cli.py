"""
CLI entry point for acrobat-convert.

Provides four subcommands:
    single   - Convert a single PDF
    batch    - Batch convert all PDFs in a directory
    check    - Validate the conversion environment
    formats  - List supported output formats
"""

import os
import sys
import json
from typing import Optional

import typer
from rich.console import Console
from rich.table import Table
from rich.panel import Panel
from rich.progress import Progress, SpinnerColumn, TextColumn

from .core import SUPPORTED_FORMATS, convert_pdf
from .manager import (
    check_environment,
    find_windows_python,
)

app = typer.Typer(
    name='acrobat-convert',
    help='Convert PDF to Word/Excel/PPTX via Acrobat Pro COM (VBScript bridge)',
    no_args_is_help=True,
)

console = Console()


def _fmt_size(n):
    """Format byte count."""
    if not n:
        return '? B'
    for unit in ('B', 'KB', 'MB', 'GB'):
        if n < 1024:
            return f'{n:.0f} {unit}'
        n /= 1024
    return f'{n:.1f} GB'


def _emit_json(data) -> None:
    """Print data as JSON to stdout."""
    json.dump(data, sys.stdout, indent=2, ensure_ascii=False)
    sys.stdout.write('\n')


@app.command()
def single(
    input_path: str = typer.Argument(..., help='Input PDF file path (WSL path)'),
    output: str = typer.Option(
        ..., '--output', '-o', help='Output file path (WSL path)',
    ),
    fmt: str = typer.Option(
        'docx', '--format', '-f', help='Output format (default: docx)',
    ),
    timeout: int = typer.Option(
        300, '--timeout', '-t', help='Timeout per file in seconds (default: 300)',
    ),
    python_exe: Optional[str] = typer.Option(
        None, '--python', help='Path to Windows Python executable',
    ),
    json_output: bool = typer.Option(
        False, '--json', help='Output result as JSON',
    ),
    verbose: bool = typer.Option(
        False, '--verbose', '-v', help='Verbose output',
    ),
) -> None:
    """Convert a single PDF file."""
    if fmt not in SUPPORTED_FORMATS:
        console.print(
            f'[red]ERROR:[/red] Unsupported format: {fmt}',
            file=sys.stderr,
        )
        console.print(
            f'Supported: {", ".join(SUPPORTED_FORMATS.keys())}',
            file=sys.stderr,
        )
        raise typer.Exit(code=1)

    if verbose:
        console.print(f'[bold]Input:[/bold]  {input_path}')
        console.print(f'[bold]Output:[/bold] {output}')
        console.print(f'[bold]Format:[/bold] {fmt}')

    result = convert_pdf(
        input_pdf=input_path,
        output_path=output,
        fmt=fmt,
        timeout=timeout,
        verbose=verbose,
    )

    if json_output:
        _emit_json(result)
    elif result.get('success'):
        dur = result.get('duration', 0)
        sz = result.get('size', 0)
        console.print(
            f'[green]OK[/green] {result.get("output_path", output)} ({_fmt_size(sz)}, {dur:.1f}s)',
        )
    else:
        console.print(
            f'[red]FAIL:[/red] {result.get("error", "unknown error")}',
        )
        raise typer.Exit(code=1)


@app.command()
def batch(
    input_dir: str = typer.Argument(
        ..., help='Directory containing PDF files (WSL path)',
    ),
    output_dir: str = typer.Option(
        ..., '--output-dir', '-d', help='Output directory (WSL path)',
    ),
    fmt: str = typer.Option(
        'docx', '--format', '-f', help='Output format (default: docx)',
    ),
    recursive: bool = typer.Option(
        False, '--recursive', '-r', help='Recurse into subdirectories',
    ),
    no_skip: bool = typer.Option(
        False, '--no-skip', help='Re-convert even if output already exists',
    ),
    timeout: int = typer.Option(
        300, '--timeout', '-t', help='Timeout per file in seconds (default: 300)',
    ),
    python_exe: Optional[str] = typer.Option(
        None, '--python', help='Path to Windows Python executable',
    ),
    json_output: bool = typer.Option(
        False, '--json', help='Output results as JSON array',
    ),
) -> None:
    """Batch convert all PDFs in a directory."""
    if fmt not in SUPPORTED_FORMATS:
        console.print(
            f'[red]ERROR:[/red] Unsupported format: {fmt}',
            file=sys.stderr,
        )
        raise typer.Exit(code=1)

    if not os.path.isdir(input_dir):
        console.print(
            f'[red]ERROR:[/red] Input directory not found: {input_dir}',
        )
        raise typer.Exit(code=1)

    # Scan PDFs
    import glob
    pattern = os.path.join(input_dir, '**', '*.pdf') if recursive else os.path.join(input_dir, '*.pdf')
    pdfs = sorted(glob.glob(pattern, recursive=recursive))

    if not pdfs:
        console.print('[yellow]No PDF files found.[/yellow]')
        raise typer.Exit(code=0)

    results = []
    ok_count = 0
    fail_count = 0
    with Progress(console=console) as progress:
        task = progress.add_task('Converting...', total=len(pdfs))
        for i, pdf in enumerate(pdfs, 1):
            rel = os.path.relpath(pdf, input_dir)
            out = os.path.join(output_dir, os.path.splitext(rel)[0] + f'.{fmt}')

            # Skip existing
            if (not no_skip) and os.path.isfile(out):
                results.append({'success': True, 'input': pdf, 'output': out, 'skipped': True})
                ok_count += 1
                progress.advance(task)
                continue

            os.makedirs(os.path.dirname(out) or '.', exist_ok=True)
            result = convert_pdf(pdf, out, fmt=fmt, timeout=timeout)
            result['input'] = pdf
            result['output'] = out
            results.append(result)

            if result.get('success'):
                ok_count += 1
            else:
                fail_count += 1
            progress.advance(task)

    if json_output:
        _emit_json(results)
    else:
        console.print(f'\n[bold]Done:[/bold] {ok_count} OK, {fail_count} failed')

    if fail_count:
        raise typer.Exit(code=1)


@app.command()
def check(
    json_output: bool = typer.Option(
        False, '--json', help='Output result as JSON',
    ),
) -> None:
    """Check the conversion environment."""
    with Progress(
        SpinnerColumn(),
        TextColumn('[progress.description]{task.description}'),
        console=console,
    ) as progress:
        task = progress.add_task('Checking environment...', total=None)

        # Check powershell
        progress.update(task, description='Checking powershell.exe...')
        env = check_environment()

    if json_output:
        _emit_json(env)
        if not env['ready']:
            raise typer.Exit(code=1)
        return

    # Build rich table
    table = Table(title='Environment Check')
    table.add_column('Component', style='bold')
    table.add_column('Status')
    table.add_column('Detail')

    status_styles = {
        'ok': '[green]OK[/green]',
        'warn': '[yellow]WARN[/yellow]',
        'fail': '[red]FAIL[/red]',
    }

    for c in env['checks']:
        table.add_row(
            c['name'],
            status_styles.get(c['status'], c['status']),
            c['detail'],
        )

    console.print(table)

    if env['ready']:
        console.print('\n[green]All checks passed. Environment is ready.[/green]')
    else:
        failures = [c for c in env['checks'] if c['status'] == 'fail']
        console.print(
            f'\n[red]{len(failures)} check(s) failed. See above for details.[/red]',
        )
        raise typer.Exit(code=1)


@app.command()
def formats(
    json_output: bool = typer.Option(
        False, '--json', help='Output as JSON',
    ),
) -> None:
    """List supported output formats."""
    if json_output:
        _emit_json(SUPPORTED_FORMATS)
        return

    table = Table(title='Supported Output Formats')
    table.add_column('Format', style='bold cyan')
    table.add_column('Acrobat Converter ID', style='dim')

    for name, conv_id in sorted(SUPPORTED_FORMATS.items()):
        table.add_row(name, conv_id)

    console.print(table)


def main() -> None:
    """Entry point for script invocation."""
    app()


if __name__ == '__main__':
    main()
