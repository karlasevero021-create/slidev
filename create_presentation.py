#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Script para converter documento DOCX em apresentação PowerPoint
"""

from docx import Document
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor
import re

def extract_content_from_docx(docx_path):
    """Extrai conteúdo estruturado do documento DOCX"""
    doc = Document(docx_path)

    content = {
        'title': '',
        'sections': []
    }

    current_section = None

    for para in doc.paragraphs:
        text = para.text.strip()

        if not text:
            continue

        # Detectar títulos baseado no estilo ou formatação
        if para.style.name.startswith('Heading 1') or para.style.name == 'Title':
            if not content['title']:
                content['title'] = text
            else:
                if current_section:
                    content['sections'].append(current_section)
                current_section = {'title': text, 'content': []}

        elif para.style.name.startswith('Heading'):
            if current_section:
                content['sections'].append(current_section)
            current_section = {'title': text, 'content': []}

        else:
            if current_section is None:
                # Se ainda não temos uma seção, criar uma padrão
                if not content['title']:
                    content['title'] = text
                    continue
                current_section = {'title': 'Introdução', 'content': []}

            current_section['content'].append(text)

    # Adicionar última seção
    if current_section:
        content['sections'].append(current_section)

    return content

def create_powerpoint(content, output_path):
    """Cria apresentação PowerPoint a partir do conteúdo estruturado"""
    prs = Presentation()
    prs.slide_width = Inches(10)
    prs.slide_height = Inches(7.5)

    # Slide de título
    slide_layout = prs.slide_layouts[0]  # Título
    slide = prs.slides.add_slide(slide_layout)

    title = slide.shapes.title
    subtitle = slide.placeholders[1]

    title.text = content['title'] if content['title'] else "InnovaPeople Consultoria Organizacional"
    title.text_frame.paragraphs[0].font.size = Pt(44)
    title.text_frame.paragraphs[0].font.bold = True
    title.text_frame.paragraphs[0].font.color.rgb = RGBColor(0, 51, 102)

    subtitle.text = "Projeto de Consultoria"
    subtitle.text_frame.paragraphs[0].font.size = Pt(28)

    # Criar slides para cada seção
    for section in content['sections']:
        slide_layout = prs.slide_layouts[1]  # Título e Conteúdo
        slide = prs.slides.add_slide(slide_layout)

        # Título do slide
        title = slide.shapes.title
        title.text = section['title']
        title.text_frame.paragraphs[0].font.size = Pt(32)
        title.text_frame.paragraphs[0].font.bold = True
        title.text_frame.paragraphs[0].font.color.rgb = RGBColor(0, 51, 102)

        # Conteúdo
        content_placeholder = slide.placeholders[1]
        text_frame = content_placeholder.text_frame
        text_frame.clear()

        # Processar conteúdo
        content_items = section['content']

        # Limitar número de itens por slide
        max_items_per_slide = 8
        items_to_show = content_items[:max_items_per_slide]

        for idx, item in enumerate(items_to_show):
            # Limitar tamanho do texto
            if len(item) > 200:
                item = item[:197] + "..."

            p = text_frame.paragraphs[0] if idx == 0 else text_frame.add_paragraph()
            p.text = item
            p.level = 0
            p.font.size = Pt(16)
            p.space_before = Pt(6)
            p.space_after = Pt(6)

        # Se houver mais conteúdo, criar slides adicionais
        remaining_items = content_items[max_items_per_slide:]
        while remaining_items:
            slide_layout = prs.slide_layouts[1]
            slide = prs.slides.add_slide(slide_layout)

            title = slide.shapes.title
            title.text = section['title'] + " (continuação)"
            title.text_frame.paragraphs[0].font.size = Pt(32)
            title.text_frame.paragraphs[0].font.bold = True
            title.text_frame.paragraphs[0].font.color.rgb = RGBColor(0, 51, 102)

            content_placeholder = slide.placeholders[1]
            text_frame = content_placeholder.text_frame
            text_frame.clear()

            items_to_show = remaining_items[:max_items_per_slide]

            for idx, item in enumerate(items_to_show):
                if len(item) > 200:
                    item = item[:197] + "..."

                p = text_frame.paragraphs[0] if idx == 0 else text_frame.add_paragraph()
                p.text = item
                p.level = 0
                p.font.size = Pt(16)
                p.space_before = Pt(6)
                p.space_after = Pt(6)

            remaining_items = remaining_items[max_items_per_slide:]

    # Salvar apresentação
    prs.save(output_path)
    print(f"Apresentação criada com sucesso: {output_path}")
    print(f"Total de slides: {len(prs.slides)}")

def main():
    docx_path = "/vercel/sandbox/uploads/InnovaPeople Consultoria Organizacional - projeto de consultoria.docx"
    output_path = "/vercel/sandbox/uploads/InnovaPeople_Consultoria_Organizacional.pptx"

    print("Extraindo conteúdo do documento DOCX...")
    content = extract_content_from_docx(docx_path)

    print(f"Título: {content['title']}")
    print(f"Número de seções encontradas: {len(content['sections'])}")

    print("\nCriando apresentação PowerPoint...")
    create_powerpoint(content, output_path)

    print("\nProcesso concluído!")

if __name__ == "__main__":
    main()
