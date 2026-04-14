import json
import click
import os
from pathlib import Path
from generator import build_document

@click.command()
@click.argument('input_file', type=click.Path(exists=True))
@click.option('--output', '-o', default='resume.docx', help='Output docx filename (e.g. resume.docx)')
@click.option('--role', '-r', help='Target role to tailor summary and keywords (e.g., "AI Engineer")')
@click.option('--pdf', is_flag=True, help='Also generate a PDF export (requires Microsoft Word on Windows/Mac)')
def main(input_file, output, role, pdf):
    """
    Generate an ATS-friendly, 1-page professional CV from a JSON file.
    """
    click.echo(f"Loading input data from {input_file}...")
    with open(input_file, 'r', encoding='utf-8') as f:
        data = json.load(f)
    
    click.echo("Building document...")
    doc = build_document(data, role)
    
    # Ensure output has .docx extension
    if not output.endswith('.docx'):
        output += '.docx'
        
    doc.save(output)
    click.secho(f"Successfully saved DOCX generated resume to: {output}", fg='green')

    if pdf:
        click.echo("Exporting to PDF...")
        try:
            from docx2pdf import convert
            # Suppress console window popping up on Windows
            import sys
            import contextlib
            
            pdf_output = str(Path(output).with_suffix('.pdf'))
            
            # Note: docx2pdf relies on Microsoft Word being installed on Windows/Mac
            convert(output, pdf_output)
            click.secho(f"Successfully saved PDF export to: {pdf_output}", fg='green')
        except ImportError:
            click.secho("Error: docx2pdf is not installed. Run 'pip install docx2pdf'", fg='red')
        except Exception as e:
            click.secho(f"PDF conversion failed: {str(e)}", fg='red')
            click.secho("Note: PDF export requires Microsoft Word to be installed on Windows/macOS.", fg='yellow')

if __name__ == '__main__':
    main()
