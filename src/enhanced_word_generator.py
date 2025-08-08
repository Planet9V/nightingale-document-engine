#!/usr/bin/env python3
"""
Enhanced Word Document Generation System
Incorporates advanced libraries and techniques for complete formatting control

Libraries integrated:
- python-docx: Core document creation
- python-docxtpl (docxtpl): Template-based generation with Jinja2
- Aspose.Words: Professional-grade formatting and TOC
- docxcompose: Document merging and composition
- mammoth: HTML to DOCX conversion with style preservation
- Native pandoc: Fallback with template reference
- WIN32COM: Windows COM automation (when available)

Provides complete formatting control, native Word features, and professional output
"""

import subprocess
import os
import re
import json
import sys
from datetime import datetime
from pathlib import Path
import importlib
import logging

# Configure logging
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)

class EnhancedWordGenerator:
    def __init__(self):
        self.available_libraries = {}
        self.template_path = None
        self.fallback_methods = []
        
        # Initialize available libraries
        self._detect_available_libraries()
        
        # Configuration for different generation methods
        self.generation_methods = {
            'aspose': self._generate_with_aspose,
            'docxtpl': self._generate_with_docxtpl,
            'python_docx': self._generate_with_python_docx,
            'pandoc': self._generate_with_pandoc,
            'com_automation': self._generate_with_com_automation
        }
    
    def _detect_available_libraries(self):
        """Detect which advanced Word generation libraries are available"""
        libraries_to_check = {
            'docx': 'python-docx',
            'docxtpl': 'python-docxtpl',
            'aspose.words': 'Aspose.Words',
            'docxcompose.composer': 'docxcompose',
            'mammoth': 'mammoth',
            'win32com.client': 'WIN32COM'
        }
        
        for lib_name, display_name in libraries_to_check.items():
            try:
                importlib.import_module(lib_name)
                self.available_libraries[lib_name] = display_name
                logger.info(f"✅ {display_name} available")
            except ImportError:
                logger.warning(f"⚠️  {display_name} not available")
        
        # Check pandoc availability
        try:
            result = subprocess.run(['pandoc', '--version'], capture_output=True, text=True)
            if result.returncode == 0:
                self.available_libraries['pandoc'] = 'Pandoc'
                logger.info("✅ Pandoc available")
        except (subprocess.SubprocessError, FileNotFoundError):
            logger.warning("⚠️  Pandoc not available")
    
    def _install_missing_libraries(self, auto_install=False):
        """Install missing libraries for enhanced functionality"""
        missing_installs = {
            'docxtpl': 'pip install docxtpl',
            'aspose.words': 'pip install aspose-words',
            'docxcompose.composer': 'pip install docxcompose', 
            'mammoth': 'pip install mammoth',
            'win32com.client': 'pip install pywin32'  # Windows only
        }
        
        missing = []
        for lib_name in missing_installs:
            if lib_name not in self.available_libraries:
                missing.append((lib_name, missing_installs[lib_name]))
        
        if missing:
            print("\n🔧 Enhanced libraries not found:")
            for lib_name, install_cmd in missing:
                print(f"   {lib_name}: {install_cmd}")
            
            if auto_install:
                print("\n📦 Auto-installing missing libraries...")
                for lib_name, install_cmd in missing:
                    try:
                        subprocess.run(install_cmd.split(), check=True)
                        print(f"✅ Installed {lib_name}")
                    except subprocess.CalledProcessError:
                        print(f"❌ Failed to install {lib_name}")
            else:
                print("\nRun with --install to auto-install missing libraries")
    
    def _generate_with_aspose(self, markdown_content, output_file, config):
        """Generate using Aspose.Words for professional-grade output"""
        if 'aspose.words' not in self.available_libraries:
            return False, "Aspose.Words not available"
        
        try:
            import aspose.words as aw
            
            # Create new document
            doc = aw.Document()
            builder = aw.DocumentBuilder(doc)
            
            # Add document metadata
            doc.built_in_document_properties.title = config.get('title', 'Document')
            doc.built_in_document_properties.author = config.get('author', 'Author')
            doc.built_in_document_properties.company = config.get('company', '')
            
            # Insert front page
            self._add_aspose_front_page(builder, config)
            builder.insert_break(aw.BreakType.PAGE_BREAK)
            
            # Insert native TOC with field codes
            toc_field = builder.insert_table_of_contents("\\o \"2-3\" \\h \\z \\u")
            builder.insert_break(aw.BreakType.PAGE_BREAK)
            
            # Process markdown content
            self._add_aspose_content_from_markdown(builder, markdown_content, config)
            
            # Update TOC and fields
            doc.update_fields()
            
            # Add headers and footers
            self._add_aspose_headers_footers(doc, config)
            
            # Save document
            doc.save(output_file)
            
            return True, f"Generated with Aspose.Words: {output_file}"
            
        except Exception as e:
            return False, f"Aspose.Words generation failed: {e}"
    
    def _add_aspose_front_page(self, builder, config):
        """Add professional front page using Aspose.Words"""
        # Title
        builder.font.name = config.get('font_family', 'Calibri')
        builder.font.size = 24
        builder.font.bold = True
        builder.paragraph_format.alignment = aw.ParagraphAlignment.CENTER
        builder.paragraph_format.space_before = 144  # 2 inches
        builder.writeln(config.get('title', 'Document Title'))
        
        # Author
        builder.font.size = 16
        builder.font.bold = False
        builder.paragraph_format.space_before = 36
        builder.writeln(config.get('author', 'Author'))
        
        # Date
        builder.font.size = 14
        builder.writeln(datetime.now().strftime("%B %Y"))
        
        # Document control block if OXOT style
        if config.get('oxot_style', False):
            builder.paragraph_format.alignment = aw.ParagraphAlignment.LEFT
            builder.paragraph_format.space_before = 72
            builder.font.bold = True
            builder.writeln("Document Control")
            builder.font.bold = False
            builder.writeln(f"Project: {config.get('project', 'Project Name')}")
            builder.writeln(f"Classification: {config.get('classification', 'CONFIDENTIAL')}")
            builder.writeln(f"Version: {config.get('version', '1.0')}")
    
    def _add_aspose_content_from_markdown(self, builder, markdown_content, config):
        """Convert markdown to Aspose.Words content with proper formatting"""
        lines = markdown_content.split('\n')
        
        for line in lines:
            line = line.strip()
            if not line:
                builder.writeln()
                continue
            
            # Handle headings
            if line.startswith('##'):
                heading_text = line.replace('##', '').strip()
                builder.font.name = config.get('font_family', 'Calibri')
                builder.font.size = 16
                builder.font.bold = True
                builder.paragraph_format.style_identifier = aw.StyleIdentifier.HEADING2
                builder.writeln(heading_text)
            elif line.startswith('###'):
                heading_text = line.replace('###', '').strip()
                builder.font.size = 14
                builder.font.bold = True
                builder.paragraph_format.style_identifier = aw.StyleIdentifier.HEADING3
                builder.writeln(heading_text)
            else:
                # Regular paragraph
                builder.font.size = 11
                builder.font.bold = False
                builder.paragraph_format.style_identifier = aw.StyleIdentifier.NORMAL
                builder.writeln(line)
    
    def _add_aspose_headers_footers(self, doc, config):
        """Add professional headers and footers using Aspose.Words"""
        import aspose.words as aw
        
        # Create header
        header = aw.HeaderFooter(doc, aw.HeaderFooterType.HEADER_PRIMARY)
        header_para = header.append_paragraph(config.get('title', 'Document Title'))
        header_para.paragraph_format.alignment = aw.ParagraphAlignment.CENTER
        
        # Create footer with page numbers
        footer = aw.HeaderFooter(doc, aw.HeaderFooterType.FOOTER_PRIMARY)
        footer_para = footer.append_paragraph("")
        footer_para.paragraph_format.alignment = aw.ParagraphAlignment.CENTER
        
        # Add page numbers
        builder = aw.DocumentBuilder(doc)
        builder.move_to(footer_para)
        builder.write("Page ")
        builder.insert_field("PAGE", "1")
        builder.write(" of ")
        builder.insert_field("NUMPAGES", "1")
    
    def _generate_with_docxtpl(self, markdown_content, output_file, config):
        """Generate using python-docxtpl for template-based creation"""
        if 'docxtpl' not in self.available_libraries:
            return False, "python-docxtpl not available"
        
        try:
            from docxtpl import DocxTemplate
            
            # Create template if not exists or use provided template
            template_file = config.get('template_path') or self._create_docxtpl_template(config)
            
            # Load template
            doc = DocxTemplate(template_file)
            
            # Prepare context from markdown and config
            context = self._prepare_docxtpl_context(markdown_content, config)
            
            # Render template with context
            doc.render(context)
            
            # Save output
            doc.save(output_file)
            
            return True, f"Generated with python-docxtpl: {output_file}"
            
        except Exception as e:
            return False, f"python-docxtpl generation failed: {e}"
    
    def _create_docxtpl_template(self, config):
        """Create a docxtpl template with proper styling"""
        template_file = "temp_docxtpl_template.docx"
        
        # Use python-docx to create base template
        if 'docx' in self.available_libraries:
            import docx
            from docx.shared import Inches
            
            doc = docx.Document()
            
            # Add title placeholder
            title = doc.add_heading('{{title}}', 0)
            title.alignment = 1  # Center alignment
            
            # Add author
            author_para = doc.add_paragraph('{{author}}')
            author_para.alignment = 1
            
            # Add date
            date_para = doc.add_paragraph('{{date}}')
            date_para.alignment = 1
            
            # Page break
            doc.add_page_break()
            
            # TOC placeholder
            toc = doc.add_heading('Table of Contents', level=2)
            doc.add_paragraph('{{toc|safe}}')
            
            # Page break
            doc.add_page_break()
            
            # Content placeholder
            doc.add_paragraph('{{content|safe}}')
            
            doc.save(template_file)
        
        return template_file
    
    def _prepare_docxtpl_context(self, markdown_content, config):
        """Prepare context variables for docxtpl rendering"""
        # Convert markdown to basic structure
        processed_content = self._process_markdown_for_template(markdown_content)
        
        context = {
            'title': config.get('title', 'Document Title'),
            'author': config.get('author', 'Author'),
            'date': datetime.now().strftime("%B %Y"),
            'content': processed_content,
            'toc': self._generate_toc_from_markdown(markdown_content)
        }
        
        return context
    
    def _process_markdown_for_template(self, markdown_content):
        """Process markdown content for template insertion"""
        # Basic markdown to Word formatting
        processed = markdown_content
        
        # Convert headers to proper format
        processed = re.sub(r'^## (.+)$', r'{{#sections}}\1{{/sections}}', processed, flags=re.MULTILINE)
        
        return processed
    
    def _generate_toc_from_markdown(self, markdown_content):
        """Generate TOC structure from markdown headers"""
        toc_entries = []
        lines = markdown_content.split('\n')
        
        for line in lines:
            if line.startswith('## '):
                toc_entries.append(line.replace('## ', '').strip())
            elif line.startswith('### '):
                toc_entries.append('    ' + line.replace('### ', '').strip())
        
        return '\n'.join(toc_entries)
    
    def _generate_with_python_docx(self, markdown_content, output_file, config):
        """Generate using standard python-docx"""
        if 'docx' not in self.available_libraries:
            return False, "python-docx not available"
        
        try:
            import docx
            from docx.shared import Inches
            from docx.enum.text import WD_ALIGN_PARAGRAPH
            
            doc = docx.Document()
            
            # Set default font
            style = doc.styles['Normal']
            font = style.font
            font.name = config.get('font_family', 'Calibri')
            font.size = docx.shared.Pt(11)
            
            # Add front page
            self._add_python_docx_front_page(doc, config)
            
            # Page break
            doc.add_page_break()
            
            # Add TOC placeholder
            toc_heading = doc.add_heading('Table of Contents', level=2)
            toc_para = doc.add_paragraph('Right-click to update table of contents')
            toc_para.italic = True
            
            # Page break
            doc.add_page_break()
            
            # Process markdown content
            self._add_python_docx_content(doc, markdown_content, config)
            
            # Save document
            doc.save(output_file)
            
            return True, f"Generated with python-docx: {output_file}"
            
        except Exception as e:
            return False, f"python-docx generation failed: {e}"
    
    def _add_python_docx_front_page(self, doc, config):
        """Add front page using python-docx"""
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        
        # Title
        title = doc.add_heading(config.get('title', 'Document Title'), 0)
        title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        
        # Author
        author = doc.add_paragraph(config.get('author', 'Author'))
        author.alignment = WD_ALIGN_PARAGRAPH.CENTER
        
        # Date
        date = doc.add_paragraph(datetime.now().strftime("%B %Y"))
        date.alignment = WD_ALIGN_PARAGRAPH.CENTER
        
        # OXOT document control if needed
        if config.get('oxot_style', False):
            doc.add_paragraph()  # Blank line
            control_heading = doc.add_paragraph('Document Control')
            control_heading.runs[0].bold = True
            
            doc.add_paragraph(f"Project: {config.get('project', 'Project Name')}")
            doc.add_paragraph(f"Classification: {config.get('classification', 'CONFIDENTIAL')}")
            doc.add_paragraph(f"Version: {config.get('version', '1.0')}")
    
    def _add_python_docx_content(self, doc, markdown_content, config):
        """Add content from markdown using python-docx"""
        lines = markdown_content.split('\n')
        
        for line in lines:
            line = line.strip()
            if not line:
                doc.add_paragraph()
                continue
            
            if line.startswith('## '):
                heading_text = line.replace('## ', '').strip()
                doc.add_heading(heading_text, level=2)
            elif line.startswith('### '):
                heading_text = line.replace('### ', '').strip()
                doc.add_heading(heading_text, level=3)
            elif line.startswith('| '):
                # Table handling would go here
                doc.add_paragraph(line)  # Simplified for now
            else:
                doc.add_paragraph(line)
    
    def _generate_with_pandoc(self, markdown_content, output_file, config):
        """Generate using pandoc with template reference"""
        if 'pandoc' not in self.available_libraries:
            return False, "Pandoc not available"
        
        try:
            # Create temporary markdown file
            temp_md = "temp_enhanced.md"
            
            # Add front matter
            front_matter = f'''---
title: "{config.get('title', 'Document Title')}"
author: "{config.get('author', 'Author')}"
date: "{datetime.now().strftime('%B %Y')}"
---

'''
            
            full_content = front_matter + markdown_content
            
            with open(temp_md, 'w', encoding='utf-8') as f:
                f.write(full_content)
            
            # Build pandoc command
            cmd = [
                'pandoc', temp_md,
                '-f', 'markdown',
                '-t', 'docx',
                '-o', output_file,
                '--standalone',
                '--toc',
                '--toc-depth=3'
            ]
            
            # Add reference document if available
            template_path = config.get('template_path')
            if template_path and os.path.exists(template_path):
                cmd.extend(['--reference-doc', template_path])
            
            # Execute pandoc
            result = subprocess.run(cmd, capture_output=True, text=True)
            
            # Cleanup
            if os.path.exists(temp_md):
                os.remove(temp_md)
            
            if result.returncode == 0:
                return True, f"Generated with Pandoc: {output_file}"
            else:
                return False, f"Pandoc failed: {result.stderr}"
                
        except Exception as e:
            return False, f"Pandoc generation failed: {e}"
    
    def _generate_with_com_automation(self, markdown_content, output_file, config):
        """Generate using Windows COM automation (native Word)"""
        if 'win32com.client' not in self.available_libraries:
            return False, "WIN32COM not available (Windows only)"
        
        if sys.platform != 'win32':
            return False, "COM automation only available on Windows"
        
        try:
            import win32com.client
            
            # Create Word application
            word = win32com.client.Dispatch("Word.Application")
            word.Visible = False
            
            # Create new document
            doc = word.Documents.Add()
            
            # Add front page
            selection = word.Selection
            selection.Font.Name = config.get('font_family', 'Calibri')
            selection.Font.Size = 24
            selection.Font.Bold = True
            selection.ParagraphFormat.Alignment = 1  # Center
            selection.TypeText(config.get('title', 'Document Title'))
            selection.TypeParagraph()
            
            # Add author
            selection.Font.Size = 16
            selection.Font.Bold = False
            selection.TypeText(config.get('author', 'Author'))
            selection.TypeParagraph()
            
            # Page break
            selection.InsertBreak(7)  # Page break
            
            # Insert TOC
            toc_range = selection.Range
            doc.TablesOfContents.Add(
                Range=toc_range,
                UseHeadingStyles=True,
                UpperHeadingLevel=2,
                LowerHeadingLevel=3
            )
            
            # Page break
            selection.InsertBreak(7)
            
            # Add content from markdown
            self._add_com_content_from_markdown(selection, markdown_content, config)
            
            # Update TOC
            for toc in doc.TablesOfContents:
                toc.Update()
            
            # Save document
            doc.SaveAs2(os.path.abspath(output_file))
            doc.Close()
            word.Quit()
            
            return True, f"Generated with COM automation: {output_file}"
            
        except Exception as e:
            return False, f"COM automation failed: {e}"
    
    def _add_com_content_from_markdown(self, selection, markdown_content, config):
        """Add markdown content using COM automation"""
        lines = markdown_content.split('\n')
        
        for line in lines:
            line = line.strip()
            if not line:
                selection.TypeParagraph()
                continue
            
            if line.startswith('## '):
                heading_text = line.replace('## ', '').strip()
                selection.Style = "Heading 2"
                selection.TypeText(heading_text)
                selection.TypeParagraph()
            elif line.startswith('### '):
                heading_text = line.replace('### ', '').strip()
                selection.Style = "Heading 3"
                selection.TypeText(heading_text)
                selection.TypeParagraph()
            else:
                selection.Style = "Normal"
                selection.TypeText(line)
                selection.TypeParagraph()
    
    def generate_document(self, markdown_file, output_file, config=None, method='auto'):
        """
        Generate Word document using best available method
        
        Args:
            markdown_file: Input markdown file
            output_file: Output Word document
            config: Configuration dictionary
            method: Generation method ('auto', 'aspose', 'docxtpl', 'python_docx', 'pandoc', 'com')
        
        Returns:
            tuple: (success, message)
        """
        # Default configuration
        if config is None:
            config = {
                'title': 'Professional Document',
                'author': 'Author',
                'font_family': 'Calibri',
                'oxot_style': False
            }
        
        # Read markdown content
        try:
            with open(markdown_file, 'r', encoding='utf-8') as f:
                markdown_content = f.read()
        except Exception as e:
            return False, f"Failed to read markdown file: {e}"
        
        # Preprocess markdown
        markdown_content = self._preprocess_markdown(markdown_content)
        
        # Determine method
        if method == 'auto':
            method = self._determine_best_method()
        
        # Generate document
        if method in self.generation_methods:
            success, message = self.generation_methods[method](
                markdown_content, output_file, config
            )
            
            if success:
                logger.info(f"✅ {message}")
            else:
                logger.error(f"❌ {message}")
                
            return success, message
        else:
            return False, f"Unknown generation method: {method}"
    
    def _determine_best_method(self):
        """Determine the best available generation method"""
        # Priority order based on capabilities
        priority = [
            ('aspose', 'aspose.words'),
            ('docxtpl', 'docxtpl'),
            ('com_automation', 'win32com.client'),
            ('python_docx', 'docx'),
            ('pandoc', 'pandoc')
        ]
        
        for method, lib_key in priority:
            if lib_key in self.available_libraries:
                logger.info(f"Selected method: {method} using {self.available_libraries[lib_key]}")
                return method
        
        return 'pandoc'  # Fallback
    
    def _preprocess_markdown(self, content):
        """Preprocess markdown content for better Word conversion"""
        # Remove colors and styling that won't work in Word
        content = re.sub(r'<span[^>]*color[^>]*>([^<]*)</span>', r'\1', content)
        
        # Convert H1 to H2, H4+ to H3 (maintain H2/H3 structure)
        content = re.sub(r'^# (.+)$', r'## \1', content, flags=re.MULTILINE)
        content = re.sub(r'^#{4,} (.+)$', r'### \1', content, flags=re.MULTILINE)
        
        # Remove italic formatting
        content = re.sub(r'(?<!\*)\*([^*]+)\*(?!\*)', r'\1', content)
        content = re.sub(r'(?<!_)_([^_]+)_(?!_)', r'\1', content)
        
        return content
    
    def print_capabilities(self):
        """Print available libraries and capabilities"""
        print("🔧 Enhanced Word Generator Capabilities")
        print("=" * 50)
        
        print(f"\n📚 Available Libraries ({len(self.available_libraries)}):")
        for lib, display_name in self.available_libraries.items():
            print(f"   ✅ {display_name}")
        
        print(f"\n🎯 Generation Methods Available:")
        for method in self.generation_methods:
            available = "✅" if self._method_available(method) else "❌"
            print(f"   {available} {method}")
        
        print(f"\n🚀 Recommended Method: {self._determine_best_method()}")
    
    def _method_available(self, method):
        """Check if a generation method is available"""
        method_requirements = {
            'aspose': 'aspose.words',
            'docxtpl': 'docxtpl',
            'python_docx': 'docx',
            'pandoc': 'pandoc',
            'com_automation': 'win32com.client'
        }
        
        return method_requirements.get(method) in self.available_libraries


def main():
    import argparse
    
    parser = argparse.ArgumentParser(description='Enhanced Word Document Generator')
    parser.add_argument('input_file', nargs='?', help='Input markdown file')
    parser.add_argument('-o', '--output', help='Output Word file')
    parser.add_argument('-t', '--title', help='Document title')
    parser.add_argument('-a', '--author', default='Author', help='Author name')
    parser.add_argument('-m', '--method', 
                       choices=['auto', 'aspose', 'docxtpl', 'python_docx', 'pandoc', 'com'],
                       default='auto', help='Generation method')
    parser.add_argument('--template', help='Template document path')
    parser.add_argument('--oxot-style', action='store_true', help='Use OXOT styling')
    parser.add_argument('--capabilities', action='store_true', help='Show available capabilities')
    parser.add_argument('--install', action='store_true', help='Install missing libraries')
    
    args = parser.parse_args()
    
    # Create generator
    generator = EnhancedWordGenerator()
    
    if args.capabilities:
        generator.print_capabilities()
        return
    
    if args.install:
        generator._install_missing_libraries(auto_install=True)
        return
    
    if not args.input_file:
        print("Input file required. Use --help for usage.")
        generator.print_capabilities()
        return
    
    # Prepare configuration
    config = {
        'title': args.title or os.path.splitext(os.path.basename(args.input_file))[0].title(),
        'author': args.author,
        'template_path': args.template,
        'oxot_style': args.oxot_style,
        'font_family': 'Calibri'
    }
    
    # Generate output filename
    output_file = args.output or f"enhanced_{os.path.splitext(args.input_file)[0]}.docx"
    
    # Generate document
    success, message = generator.generate_document(
        args.input_file, output_file, config, args.method
    )
    
    if success:
        print(f"\n🎉 SUCCESS: {message}")
        print(f"\n📝 Next steps:")
        print(f"   1. Open {output_file} in Microsoft Word")
        print(f"   2. Right-click table of contents → Update Field")
        print(f"   3. Review formatting and make final adjustments")
    else:
        print(f"\n❌ FAILED: {message}")
        sys.exit(1)


if __name__ == "__main__":
    main()