"""
HTML to PowerPoint Converter
Converts HTML files to PowerPoint presentations with text, tables, and images.
"""

import os
import re
import requests
from io import BytesIO
from bs4 import BeautifulSoup
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from PIL import Image


class HTMLToPPTConverter:
    """Converts HTML content to PowerPoint presentations."""
    
    def __init__(self):
        self.prs = None
        self.slide_width = Inches(10)
        self.slide_height = Inches(7.5)
        self.margin = Inches(0.5)
        
    def convert(self, html_file_path, output_ppt_path):
        """
        Convert an HTML file to a PowerPoint presentation.
        
        Args:
            html_file_path (str): Path to the input HTML file
            output_ppt_path (str): Path for the output PowerPoint file
        """
        # Read HTML file
        with open(html_file_path, 'r', encoding='utf-8') as f:
            html_content = f.read()
        
        # Parse HTML
        soup = BeautifulSoup(html_content, 'lxml')
        
        # Create presentation
        self.prs = Presentation()
        self.prs.slide_width = self.slide_width
        self.prs.slide_height = self.slide_height
        
        # Extract and process content
        self._process_html_content(soup, os.path.dirname(html_file_path))
        
        # Save presentation
        self.prs.save(output_ppt_path)
        print(f"PowerPoint presentation saved to: {output_ppt_path}")
        
    def _process_html_content(self, soup, base_path):
        """Process HTML content and create slides."""
        # Get body content
        body = soup.find('body')
        if not body:
            body = soup
        
        # Check if HTML has div.slide structure (presentation format)
        slide_divs = body.find_all('div', class_='slide')
        
        if slide_divs:
            # Process each slide div as a separate PowerPoint slide
            print(f"Found {len(slide_divs)} slides in HTML")
            for idx, slide_div in enumerate(slide_divs, 1):
                print(f"Processing slide {idx}...")
                self._process_slide_div(slide_div, base_path)
        else:
            # Fallback to legacy processing for non-slide-based HTML
            self._process_legacy_html(body, base_path)
        
        # If no content was added, create a title slide
        if len(self.prs.slides) == 0:
            self._add_title_slide("Converted from HTML")
    
    def _process_slide_div(self, slide_div, base_path):
        """Process a single slide div and create a PowerPoint slide."""
        # Create a new slide
        ppt_slide = self._add_blank_slide()
        current_y = self.margin
        self.current_slide = ppt_slide
        self.current_base_path = base_path
        self.overflow_content = []  # Track content that doesn't fit
        
        # Add logo if present (top-right corner)
        logo_img = slide_div.find('img', class_='slide-logo')
        if logo_img:
            self._add_logo_to_slide(ppt_slide, logo_img, base_path)
            self.logo_img = logo_img  # Save for continuation slides
        else:
            self.logo_img = None
        
        # Check if it's a title slide
        is_title_slide = 'title-slide' in slide_div.get('class', [])
        
        if is_title_slide:
            # Process title slide specially
            h1 = slide_div.find('h1')
            if h1:
                current_y = self._add_text_box(ppt_slide, h1.get_text(strip=True), current_y, font_size=44, bold=True, center=True)
            
            subtitle = slide_div.find('p', class_='subtitle')
            if subtitle:
                current_y = self._add_text_box(ppt_slide, subtitle.get_text(strip=True), current_y, font_size=20, center=True)
            
            # Add remaining paragraphs
            for p in slide_div.find_all('p', recursive=False):
                if 'subtitle' not in p.get('class', []):
                    text = p.get_text(strip=True)
                    if text:
                        current_y = self._add_text_box(ppt_slide, text, current_y, font_size=14, center=True)
        else:
            # Process regular slide
            # Add slide header/title
            slide_header = slide_div.find('div', class_='slide-header')
            if slide_header:
                title_div = slide_header.find('div', class_='slide-title')
                if title_div:
                    current_y = self._add_text_box(ppt_slide, title_div.get_text(strip=True), current_y, font_size=28, bold=True)
                
                subtitle_div = slide_header.find('div', class_='slide-subtitle')
                if subtitle_div:
                    current_y = self._add_text_box(ppt_slide, subtitle_div.get_text(strip=True), current_y, font_size=16)
                
                current_y += Inches(0.2)
            
            # Process all content elements in order
            self._process_slide_content(ppt_slide, slide_div, base_path, current_y)
    
    def _process_slide_content(self, ppt_slide, container, base_path, start_y):
        """Process content within a slide container."""
        current_y = start_y
        
        # Get direct children to maintain structure
        for element in container.find_all(recursive=False):
            # Skip style, script, and specific header elements only
            if element.name in ['style', 'script']:
                continue
            if element.name == 'div' and 'slide-header' in element.get('class', []):
                continue
            if element.name == 'div' and 'bottom-slide-number' in element.get('class', []):
                continue
            
            # Process different element types
            if element.name in ['h1', 'h2', 'h3', 'h4', 'h5', 'h6']:
                size_map = {'h1': 32, 'h2': 24, 'h3': 20, 'h4': 18, 'h5': 16, 'h6': 14}
                current_y = self._add_text_box(ppt_slide, element.get_text(strip=True), current_y, 
                                              font_size=size_map.get(element.name, 18), bold=True)
            
            elif element.name == 'p' and element.get_text(strip=True):
                current_y = self._add_text_box(ppt_slide, element.get_text(strip=True), current_y)
            
            elif element.name in ['ul', 'ol']:
                current_y = self._add_list(ppt_slide, element, current_y)
            
            elif element.name == 'table':
                self._add_table_to_slide(ppt_slide, element, current_y)
                current_y += Inches(3)
            
            elif element.name == 'img':
                # Skip logo images (already added to top-right corner)
                if 'slide-logo' not in element.get('class', []):
                    current_y = self._add_image(ppt_slide, element, base_path, current_y)
            
            elif element.name == 'div':
                # Recursively process div content
                # Handle special div classes
                classes = element.get('class', [])
                
                if 'data-grid' in classes:
                    current_y = self._process_data_grid(ppt_slide, element, current_y)
                elif 'data-table' in classes or element.find('table'):
                    table = element.find('table')
                    if table:
                        self._add_table_to_slide(ppt_slide, table, current_y)
                        current_y += Inches(3)
                elif 'key-insight' in classes or 'quote' in classes:
                    text = element.get_text(strip=True)
                    if text:
                        current_y = self._add_text_box(ppt_slide, text, current_y, font_size=14)
                elif 'chart-container' in classes:
                    current_y = self._process_chart_container(ppt_slide, element, current_y)
                elif 'waterfall-chart' in classes:
                    current_y = self._add_waterfall_chart(ppt_slide, element, current_y)
                elif 'heatmap' in classes:
                    current_y = self._add_heatmap(ppt_slide, element, current_y)
                elif 'slide-with-sidebar' in classes:
                    current_y = self._process_sidebar_layout(ppt_slide, element, base_path, current_y)
                elif 'main-content' in classes or 'sidebar' in classes:
                    current_y = self._process_nested_div(ppt_slide, element, base_path, current_y)
                else:
                    # Check for circular badges
                    if self._has_circular_badge(element):
                        current_y = self._add_circular_badges(ppt_slide, element, current_y)
                    else:
                        # Process nested content
                        current_y = self._process_nested_div(ppt_slide, element, base_path, current_y)
    
    def _process_data_grid(self, ppt_slide, grid_element, start_y):
        """Process data-grid elements."""
        current_y = start_y
        data_boxes = grid_element.find_all('div', class_='data-box')
        
        if not data_boxes:
            return current_y
        
        # Add a visual separator
        current_y = self._add_text_box(ppt_slide, "Key Metrics:", current_y, font_size=14, bold=True)
        current_y += Inches(0.1)
        
        for box in data_boxes:
            metric_value = box.find('div', class_='metric-value')
            metric_label = box.find('div', class_='metric-label')
            metric_change = box.find('div', class_='metric-change')
            
            if metric_value and metric_label:
                value_text = metric_value.get_text(strip=True)
                label_text = metric_label.get_text(strip=True)
                change_text = metric_change.get_text(strip=True) if metric_change else ""
                
                # Format: VALUE - LABEL (CHANGE)
                full_text = f"{value_text} - {label_text}"
                if change_text:
                    full_text += f" ({change_text})"
                
                current_y = self._add_text_box(ppt_slide, full_text, current_y, font_size=14, bold=True)
        
        return current_y + Inches(0.3)
    
    def _process_nested_div(self, ppt_slide, div_element, base_path, start_y):
        """Process nested div content."""
        current_y = start_y
        
        for child in div_element.children:
            if hasattr(child, 'name') and child.name:
                if child.name in ['h1', 'h2', 'h3', 'h4', 'h5', 'h6']:
                    size_map = {'h1': 32, 'h2': 24, 'h3': 20, 'h4': 18, 'h5': 16, 'h6': 14}
                    current_y = self._add_text_box(ppt_slide, child.get_text(strip=True), current_y,
                                                  font_size=size_map.get(child.name, 18), bold=True)
                elif child.name == 'p' and child.get_text(strip=True):
                    current_y = self._add_text_box(ppt_slide, child.get_text(strip=True), current_y)
                elif child.name in ['ul', 'ol']:
                    current_y = self._add_list(ppt_slide, child, current_y)
                elif child.name == 'table':
                    self._add_table_to_slide(ppt_slide, child, current_y)
                    current_y += Inches(3)
                elif child.name == 'img':
                    # Skip logo images (already added to top-right corner)
                    if 'slide-logo' not in child.get('class', []):
                        current_y = self._add_image(ppt_slide, child, base_path, current_y)
                elif child.name == 'div':
                    # Recursively process nested divs
                    classes = child.get('class', [])
                    if 'data-grid' in classes:
                        current_y = self._process_data_grid(ppt_slide, child, current_y)
                    elif 'heatmap' in classes:
                        current_y = self._add_heatmap(ppt_slide, child, current_y)
                    elif 'waterfall-chart' in classes:
                        current_y = self._add_waterfall_chart(ppt_slide, child, current_y)
                    elif child.find('table'):
                        table = child.find('table')
                        if table:
                            self._add_table_to_slide(ppt_slide, table, current_y)
                            current_y += Inches(3)
                    else:
                        # Continue processing nested content
                        current_y = self._process_nested_div(ppt_slide, child, base_path, current_y)
        
        return current_y
    
    def _add_logo_to_slide(self, slide, img_element, base_path):
        """Add logo image to top-right corner of slide."""
        src = img_element.get('src')
        if not src:
            return
        
        try:
            # Handle different image sources
            if src.startswith('http://') or src.startswith('https://'):
                response = requests.get(src, timeout=10)
                image_stream = BytesIO(response.content)
            else:
                # Local file
                if not os.path.isabs(src):
                    src = os.path.join(base_path, src)
                
                if not os.path.exists(src):
                    print(f"Warning: Logo image not found: {src}")
                    return
                
                image_stream = src
            
            # Get image dimensions
            if isinstance(image_stream, str):
                img = Image.open(image_stream)
            else:
                img = Image.open(image_stream)
            
            img_width, img_height = img.size
            
            # Logo size (small, top-right corner)
            logo_width = Inches(1.2)
            logo_height = logo_width * (img_height / img_width)
            
            # Position in top-right corner
            left = int(self.slide_width - logo_width - Inches(0.3))
            top = int(Inches(0.3))
            
            # Add image
            if isinstance(image_stream, str):
                slide.shapes.add_picture(image_stream, left, top, int(logo_width), int(logo_height))
            else:
                image_stream.seek(0)
                slide.shapes.add_picture(image_stream, left, top, int(logo_width), int(logo_height))
            
        except Exception as e:
            print(f"Warning: Could not add logo {src}: {str(e)}")
    
    def _has_circular_badge(self, element):
        """Check if element contains circular badge pattern."""
        # Check if this div or any child has circular badge styling
        for div in element.find_all('div', recursive=True):
            style_attr = div.get('style', '')
            if 'border-radius: 50%' in style_attr or 'border-radius:50%' in style_attr:
                return True
        return False
    
    def _add_circular_badges(self, ppt_slide, container, start_y):
        """Add circular badges as shapes in PowerPoint."""
        current_y = start_y
        
        # Find all circular badge divs
        badge_divs = []
        for div in container.find_all('div', recursive=True):
            style = div.get('style', '')
            if 'border-radius: 50%' in style or 'border-radius:50%' in style:
                badge_divs.append(div)
        
        if not badge_divs:
            return current_y
        
        # Calculate positions for badges (3 across) - smaller to fit better
        num_badges = len(badge_divs)
        badge_size = Inches(0.9)  # Reduced from 1.2
        spacing = Inches(0.2)  # Reduced from 0.3
        total_width = self.slide_width - 2 * self.margin
        start_x = int(self.margin + (total_width - (num_badges * badge_size + (num_badges - 1) * spacing)) / 2)
        
        for idx, badge_div in enumerate(badge_divs):
            # Get badge text (percentage/number)
            badge_text = badge_div.get_text(strip=True)
            
            # Get parent div to find label
            parent = badge_div.parent
            label_h3 = parent.find('h3') if parent else None
            label_text = label_h3.get_text(strip=True) if label_h3 else ''
            
            description_p = parent.find('p') if parent else None
            description = description_p.get_text(strip=True) if description_p else ''
            
            # Calculate position
            x_pos = int(start_x + idx * (badge_size + spacing))
            y_pos = int(current_y)
            
            # Add circle shape
            circle = ppt_slide.shapes.add_shape(
                MSO_SHAPE.OVAL,
                int(x_pos), int(y_pos),
                int(badge_size), int(badge_size)
            )
            
            # Format circle
            circle.fill.solid()
            circle.fill.fore_color.rgb = RGBColor(26, 26, 26)
            circle.line.color.rgb = RGBColor(26, 26, 26)
            
            # Add text to circle
            text_frame = circle.text_frame
            text_frame.clear()
            p = text_frame.paragraphs[0]
            p.text = badge_text
            p.font.size = Pt(24)  # Reduced from 32
            p.font.bold = True
            p.font.color.rgb = RGBColor(255, 255, 255)
            p.alignment = PP_ALIGN.CENTER
            try:
                from pptx.enum.text import MSO_ANCHOR
                text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
            except:
                pass  # Skip if not supported
            
            # Add label below circle
            label_y = int(y_pos + badge_size + Inches(0.1))
            if label_text:
                label_box = ppt_slide.shapes.add_textbox(
                    int(x_pos), int(label_y),
                    int(badge_size), int(Inches(0.4))
                )
                label_frame = label_box.text_frame
                label_frame.word_wrap = True
                label_p = label_frame.paragraphs[0]
                label_p.text = label_text
                label_p.font.size = Pt(10)  # Reduced from 12
                label_p.font.bold = True
                label_p.alignment = PP_ALIGN.CENTER
            
            # Add description below label
            if description:
                desc_y = int(label_y + Inches(0.4))
                desc_box = ppt_slide.shapes.add_textbox(
                    int(x_pos), int(desc_y),
                    int(badge_size), int(Inches(0.5))
                )
                desc_frame = desc_box.text_frame
                desc_frame.word_wrap = True
                desc_p = desc_frame.paragraphs[0]
                desc_p.text = description
                desc_p.font.size = Pt(8)  # Reduced from 9
                desc_p.alignment = PP_ALIGN.CENTER
        
        return current_y + badge_size + Inches(0.8)  # Reduced spacing
    
    def _process_chart_container(self, ppt_slide, container, start_y):
        """Process chart-container with title and chart."""
        current_y = start_y
        
        # Add chart title
        chart_title = container.find('div', class_='chart-title')
        if chart_title:
            title_text = chart_title.get_text(strip=True)
            current_y = self._add_text_box(ppt_slide, title_text, current_y, font_size=16, bold=True)
            current_y += Inches(0.1)
        
        # Find and process waterfall chart
        waterfall = container.find('div', class_='waterfall-chart')
        if waterfall:
            current_y = self._add_waterfall_chart(ppt_slide, waterfall, current_y)
        
        return current_y
    
    def _process_sidebar_layout(self, ppt_slide, container, base_path, start_y):
        """Process slide-with-sidebar layout."""
        current_y = start_y
        
        # Process main-content
        main_content = container.find('div', class_='main-content')
        if main_content:
            # Process all children in main content
            for child in main_content.find_all(recursive=False):
                if child.name == 'h3':
                    current_y = self._add_text_box(ppt_slide, child.get_text(strip=True), current_y, font_size=18, bold=True)
                elif child.name == 'h4':
                    current_y = self._add_text_box(ppt_slide, child.get_text(strip=True), current_y, font_size=14, bold=True)
                elif child.name == 'p':
                    text = child.get_text(strip=True)
                    if text:
                        current_y = self._add_text_box(ppt_slide, text, current_y, font_size=12)
                elif child.name == 'div':
                    classes = child.get('class', [])
                    if 'heatmap' in classes:
                        current_y = self._add_heatmap(ppt_slide, child, current_y)
                    elif 'data-grid' in classes:
                        current_y = self._process_data_grid(ppt_slide, child, current_y)
                    elif 'data-table' in classes or child.find('table'):
                        table = child.find('table')
                        if table:
                            self._add_table_to_slide(ppt_slide, table, current_y)
                            current_y += Inches(2)
                    else:
                        # Process nested content
                        current_y = self._process_nested_div(ppt_slide, child, base_path, current_y)
                elif child.name == 'table':
                    self._add_table_to_slide(ppt_slide, child, current_y)
                    current_y += Inches(2)
                elif child.name in ['ul', 'ol']:
                    current_y = self._add_list(ppt_slide, child, current_y)
        
        # Process sidebar content - this is important!
        sidebar = container.find('div', class_='sidebar')
        if sidebar:
            # Add visual separator
            current_y += Inches(0.2)
            current_y = self._add_text_box(ppt_slide, "─" * 50, current_y, font_size=10)
            current_y += Inches(0.1)
            
            for child in sidebar.find_all(recursive=False):
                if child.name == 'h3':
                    current_y = self._add_text_box(ppt_slide, child.get_text(strip=True), current_y, font_size=16, bold=True)
                elif child.name == 'h4':
                    current_y = self._add_text_box(ppt_slide, child.get_text(strip=True), current_y, font_size=14, bold=True)
                elif child.name == 'p':
                    text = child.get_text(strip=True)
                    if text:
                        current_y = self._add_text_box(ppt_slide, text, current_y, font_size=11)
                elif child.name == 'ul':
                    current_y = self._add_list(ppt_slide, child, current_y)
                elif child.name == 'ol':
                    current_y = self._add_list(ppt_slide, child, current_y)
                elif child.name == 'div':
                    classes = child.get('class', [])
                    if 'key-insight' in classes:
                        text = child.get_text(strip=True)
                        if text:
                            current_y = self._add_text_box(ppt_slide, "💡 " + text, current_y, font_size=11, bold=True)
                    elif 'data-grid' in classes:
                        current_y = self._process_data_grid(ppt_slide, child, current_y)
                    else:
                        current_y = self._process_nested_div(ppt_slide, child, base_path, current_y)
        
        return current_y
    
    def _add_waterfall_chart(self, ppt_slide, chart_element, start_y):
        """Add waterfall chart as bar shapes."""
        current_y = start_y
        
        # Find all bars
        bars = chart_element.find_all('div', class_='waterfall-bar')
        if not bars:
            return current_y
        
        # Chart dimensions - reduced to fit better
        chart_height = Inches(2)  # Reduced from 3
        chart_width = self.slide_width - 2 * self.margin
        bar_width = (chart_width - Inches(0.1) * (len(bars) - 1)) / len(bars)
        
        for idx, bar in enumerate(bars):
            # Get height percentage
            style = bar.get('style', '')
            height_match = re.search(r'height:\s*(\d+)%', style)
            if not height_match:
                continue
            
            height_percent = int(height_match.group(1))
            bar_height = chart_height * (height_percent / 100)
            
            # Get bar value and label
            spans = bar.find_all('span')
            bar_value = spans[0].get_text(strip=True) if len(spans) > 0 else ''
            bar_label = spans[1].get_text(strip=True) if len(spans) > 1 else ''
            
            # Check if positive/negative
            is_positive = 'positive' in bar.get('class', [])
            bar_color = RGBColor(40, 167, 69) if is_positive else RGBColor(26, 26, 26)
            
            # Calculate position
            x_pos = int(self.margin + idx * (bar_width + Inches(0.1)))
            y_pos = int(current_y + (chart_height - bar_height))
            
            # Add bar rectangle
            bar_shape = ppt_slide.shapes.add_shape(
                MSO_SHAPE.RECTANGLE,
                int(x_pos), int(y_pos),
                int(bar_width), int(bar_height)
            )
            bar_shape.fill.solid()
            bar_shape.fill.fore_color.rgb = bar_color
            bar_shape.line.color.rgb = bar_color
            
            # Add value text on bar
            if bar_value:
                text_frame = bar_shape.text_frame
                text_frame.clear()
                p = text_frame.paragraphs[0]
                p.text = bar_value
                p.font.size = Pt(14)
                p.font.bold = True
                p.font.color.rgb = RGBColor(255, 255, 255)
                p.alignment = PP_ALIGN.CENTER
                try:
                    from pptx.enum.text import MSO_ANCHOR
                    text_frame.vertical_anchor = MSO_ANCHOR.BOTTOM
                except:
                    pass  # Skip if not supported
            
            # Add label below chart
            if bar_label:
                label_y = int(current_y + chart_height + Inches(0.1))
                label_box = ppt_slide.shapes.add_textbox(
                    int(x_pos), int(label_y),
                    int(bar_width), int(Inches(0.4))
                )
                label_frame = label_box.text_frame
                label_frame.word_wrap = True
                label_p = label_frame.paragraphs[0]
                label_p.text = bar_label
                label_p.font.size = Pt(8)
                label_p.alignment = PP_ALIGN.CENTER
        
        return current_y + chart_height + Inches(0.3)  # Reduced spacing
    
    def _add_heatmap(self, ppt_slide, heatmap_element, start_y):
        """Add heatmap as colored rectangles."""
        current_y = start_y
        
        # Find all heatmap cells
        cells = heatmap_element.find_all('div', class_='heatmap-cell')
        if not cells:
            return current_y
        
        # Determine grid layout from style
        style = heatmap_element.get('style', '')
        cols_match = re.search(r'grid-template-columns:\s*repeat\((\d+)', style)
        num_cols = int(cols_match.group(1)) if cols_match else 4
        num_rows = (len(cells) + num_cols - 1) // num_cols
        
        # Cell dimensions - smaller to fit better
        cell_width = (self.slide_width - 2 * self.margin - Inches(0.05) * (num_cols - 1)) / num_cols
        cell_height = Inches(0.6)  # Reduced from 0.8
        
        # Color mapping
        color_map = {
            'heat-low': RGBColor(76, 175, 80),      # Green
            'heat-medium': RGBColor(255, 193, 7),   # Yellow
            'heat-high': RGBColor(255, 87, 34),     # Orange
            'heat-critical': RGBColor(183, 28, 28)  # Red
        }
        
        for idx, cell in enumerate(cells):
            row = idx // num_cols
            col = idx % num_cols
            
            # Get cell color
            cell_classes = cell.get('class', [])
            cell_color = RGBColor(128, 128, 128)  # Default gray
            for heat_class, color in color_map.items():
                if heat_class in cell_classes:
                    cell_color = color
                    break
            
            # Calculate position
            x_pos = int(self.margin + col * (cell_width + Inches(0.05)))
            y_pos = int(current_y + row * (cell_height + Inches(0.05)))
            
            # Add rectangle
            rect = ppt_slide.shapes.add_shape(
                MSO_SHAPE.RECTANGLE,
                int(x_pos), int(y_pos),
                int(cell_width), int(cell_height)
            )
            rect.fill.solid()
            rect.fill.fore_color.rgb = cell_color
            rect.line.color.rgb = cell_color
            
            # Add cell text
            cell_text = cell.get_text(strip=True)
            if cell_text:
                text_frame = rect.text_frame
                text_frame.clear()
                text_frame.word_wrap = True
                p = text_frame.paragraphs[0]
                p.text = cell_text
                p.font.size = Pt(7)  # Reduced from 8
                p.font.bold = True
                p.font.color.rgb = RGBColor(255, 255, 255)
                p.alignment = PP_ALIGN.CENTER
                try:
                    from pptx.enum.text import MSO_ANCHOR
                    text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
                except:
                    pass  # Skip if not supported
        
        total_height = num_rows * (cell_height + Inches(0.05))
        return current_y + total_height + Inches(0.3)
    
    def _process_legacy_html(self, body, base_path):
        """Legacy processing for non-slide-based HTML."""
        current_slide = None
        current_y = self.margin
        
        for element in body.descendants:
            if element.name is None:  # Skip text nodes
                continue
                
            # Headings create new slides
            if element.name in ['h1', 'h2', 'h3', 'h4', 'h5', 'h6']:
                current_slide = self._add_title_slide(element.get_text(strip=True))
                current_y = Inches(1.5)
                
            # Paragraphs
            elif element.name == 'p' and element.get_text(strip=True):
                if current_slide is None:
                    current_slide = self._add_blank_slide()
                    current_y = self.margin
                current_y = self._add_text_box(current_slide, element.get_text(strip=True), current_y)
                
            # Lists
            elif element.name in ['ul', 'ol']:
                if current_slide is None:
                    current_slide = self._add_blank_slide()
                    current_y = self.margin
                current_y = self._add_list(current_slide, element, current_y)
                
            # Tables
            elif element.name == 'table':
                if current_slide is None:
                    current_slide = self._add_blank_slide()
                    current_y = self.margin
                current_slide = self._add_table_slide(element)
                current_y = self.margin
                
            # Images
            elif element.name == 'img':
                if current_slide is None:
                    current_slide = self._add_blank_slide()
                    current_y = self.margin
                current_y = self._add_image(current_slide, element, base_path, current_y)
    
    def _add_title_slide(self, title_text):
        """Add a title slide."""
        slide_layout = self.prs.slide_layouts[5]  # Blank layout
        slide = self.prs.slides.add_slide(slide_layout)
        
        # Add title
        left = self.margin
        top = Inches(0.5)
        width = self.slide_width - 2 * self.margin
        height = Inches(1)
        
        title_box = slide.shapes.add_textbox(left, top, width, height)
        text_frame = title_box.text_frame
        text_frame.word_wrap = True
        
        p = text_frame.paragraphs[0]
        p.text = title_text
        p.font.size = Pt(32)
        p.font.bold = True
        p.font.color.rgb = RGBColor(0, 0, 0)
        
        return slide
    
    def _add_blank_slide(self):
        """Add a blank slide."""
        slide_layout = self.prs.slide_layouts[6]  # Blank layout
        slide = self.prs.slides.add_slide(slide_layout)
        return slide
    
    def _add_text_box(self, slide, text, y_position, font_size=14, bold=False, center=False):
        """Add a text box to a slide."""
        if not text or not text.strip():
            return y_position
        
        # Check if we're running out of space
        if y_position > self.slide_height - Inches(0.8):
            return y_position  # Stop adding content if too close to bottom
            
        left = int(self.margin)
        width = int(self.slide_width - 2 * self.margin)
        
        # Calculate height based on text length - more conservative
        chars_per_line = 100  # Adjust based on font size
        if font_size > 16:
            chars_per_line = 60
        elif font_size < 12:
            chars_per_line = 120
            
        estimated_lines = max(1, len(text) / chars_per_line)
        height = Inches(0.25 * estimated_lines)
        height = max(height, Inches(0.35))
        height = min(height, Inches(1.5))  # Cap maximum height
        
        # Ensure content stays within slide bounds
        available_space = self.slide_height - self.margin - y_position
        if height > available_space:
            if available_space < Inches(0.3):
                return y_position  # Skip if no meaningful space
        
        # print(f"  Adding text at Y={int(y_position)}: {text[:50]}...")
        text_box = slide.shapes.add_textbox(int(left), int(y_position), int(width), int(height))
        text_frame = text_box.text_frame
        text_frame.word_wrap = True
        text_frame.margin_left = Inches(0.1)
        text_frame.margin_right = Inches(0.1)
        text_frame.margin_top = Inches(0.05)
        text_frame.margin_bottom = Inches(0.05)
        
        p = text_frame.paragraphs[0]
        p.text = text
        p.font.size = Pt(font_size)
        p.font.bold = bold
        p.font.color.rgb = RGBColor(0, 0, 0)
        
        if center:
            p.alignment = PP_ALIGN.CENTER
        
        # Reduce spacing between elements
        spacing = Inches(0.08) if font_size < 14 else Inches(0.1)
        return y_position + height + spacing
    
    def _add_list(self, slide, list_element, y_position):
        """Add a list to a slide."""
        items = list_element.find_all('li', recursive=False)
        
        for item in items:
            text = item.get_text(strip=True)
            if text and y_position < self.slide_height - Inches(1):
                y_position = self._add_text_box(slide, f"• {text}", y_position, font_size=12)
        
        return y_position + Inches(0.1)
    
    def _add_table_slide(self, table_element):
        """Add a table to a new slide."""
        slide = self._add_blank_slide()
        self._add_table_to_slide(slide, table_element, Inches(1))
        return slide
    
    def _add_table_to_slide(self, slide, table_element, y_position):
        """Add a table to an existing slide at specified position."""
        # Extract table data
        rows_data = []
        
        # Get headers
        headers = []
        thead = table_element.find('thead')
        if thead:
            header_row = thead.find('tr')
            if header_row:
                headers = [th.get_text(strip=True) for th in header_row.find_all(['th', 'td'])]
                rows_data.append(headers)
        
        # Get body rows
        tbody = table_element.find('tbody')
        if tbody:
            for row in tbody.find_all('tr'):
                row_data = [td.get_text(strip=True) for td in row.find_all(['td', 'th'])]
                rows_data.append(row_data)
        else:
            # No tbody, get all rows except header
            for row in table_element.find_all('tr'):
                if thead and row.parent == thead:
                    continue
                row_data = [td.get_text(strip=True) for td in row.find_all(['td', 'th'])]
                rows_data.append(row_data)
        
        if not rows_data:
            return
        
        # Determine table dimensions
        num_cols = max(len(row) for row in rows_data)
        
        # Pad rows to have same number of columns
        for row in rows_data:
            while len(row) < num_cols:
                row.append('')
        
        # Calculate available height
        available_height = self.slide_height - y_position - self.margin
        
        # Estimate rows that can fit (approximately 0.3 inches per row)
        max_rows_per_slide = int(available_height / Inches(0.3))
        max_rows_per_slide = max(5, min(max_rows_per_slide, 20))  # Between 5 and 20 rows
        
        # Split table if too large
        if len(rows_data) > max_rows_per_slide:
            # Add first part to current slide
            first_chunk = rows_data[:max_rows_per_slide]
            self._create_table_on_slide(slide, first_chunk, y_position, num_cols)
            
            # Create continuation slides for remaining rows
            remaining_rows = rows_data[max_rows_per_slide:]
            while remaining_rows:
                # Create new slide
                cont_slide = self._add_blank_slide()
                if self.logo_img:
                    self._add_logo_to_slide(cont_slide, self.logo_img, self.current_base_path)
                
                # Add header row + next chunk
                chunk_size = max_rows_per_slide - 1  # Leave room for header
                chunk = [headers] + remaining_rows[:chunk_size] if headers else remaining_rows[:chunk_size]
                self._create_table_on_slide(cont_slide, chunk, self.margin, num_cols)
                
                remaining_rows = remaining_rows[chunk_size:]
        else:
            self._create_table_on_slide(slide, rows_data, y_position, num_cols)
    
    def _create_table_on_slide(self, slide, rows_data, y_position, num_cols):
        """Create a table on a slide with given data."""
        num_rows = len(rows_data)
        
        # Create table - adjust size to fit available space
        left = int(self.margin)
        top = int(y_position)
        width = int(self.slide_width - 2 * self.margin)
        
        # Calculate height based on number of rows
        row_height = Inches(0.3)
        table_height = min(row_height * num_rows, self.slide_height - y_position - self.margin)
        height = int(table_height)
        
        table = slide.shapes.add_table(num_rows, num_cols, left, top, width, height).table
        
        # Fill table
        for i, row_data in enumerate(rows_data):
            for j, cell_text in enumerate(row_data):
                cell = table.cell(i, j)
                cell.text = cell_text
                
                # Format header row
                if i == 0:
                    cell.fill.solid()
                    cell.fill.fore_color.rgb = RGBColor(26, 26, 26)
                    for paragraph in cell.text_frame.paragraphs:
                        for run in paragraph.runs:
                            run.font.color.rgb = RGBColor(255, 255, 255)
                            run.font.bold = True
                            run.font.size = Pt(10)
                else:
                    for paragraph in cell.text_frame.paragraphs:
                        for run in paragraph.runs:
                            run.font.size = Pt(9)
    
    def _add_image(self, slide, img_element, base_path, y_position):
        """Add an image to a slide."""
        src = img_element.get('src')
        if not src:
            return y_position
        
        try:
            # Handle different image sources
            if src.startswith('http://') or src.startswith('https://'):
                # Download remote image
                response = requests.get(src, timeout=10)
                image_stream = BytesIO(response.content)
            else:
                # Local file
                if not os.path.isabs(src):
                    src = os.path.join(base_path, src)
                
                if not os.path.exists(src):
                    print(f"Warning: Image not found: {src}")
                    return y_position
                
                image_stream = src
            
            # Get image dimensions
            if isinstance(image_stream, str):
                img = Image.open(image_stream)
            else:
                img = Image.open(image_stream)
            
            img_width, img_height = img.size
            
            # Calculate scaled dimensions
            max_width = self.slide_width - 2 * self.margin
            max_height = Inches(3)
            
            aspect_ratio = img_width / img_height
            
            if img_width > img_height:
                width = min(max_width, Inches(5))
                height = width / aspect_ratio
            else:
                height = min(max_height, Inches(3))
                width = height * aspect_ratio
            
            # Check if we need a new slide
            if y_position + height > self.slide_height - self.margin:
                slide = self._add_blank_slide()
                y_position = self.margin
            
            # Add image
            left = self.margin
            
            if isinstance(image_stream, str):
                slide.shapes.add_picture(image_stream, left, y_position, width, height)
            else:
                image_stream.seek(0)
                slide.shapes.add_picture(image_stream, left, y_position, width, height)
            
            return y_position + height + Inches(0.2)
            
        except Exception as e:
            print(f"Warning: Could not add image {src}: {str(e)}")
            return y_position
    
    def convert_from_string(self, html_string, output_ppt_path, base_path='.'):
        """
        Convert HTML string to PowerPoint presentation.
        
        Args:
            html_string (str): HTML content as string
            output_ppt_path (str): Path for the output PowerPoint file
            base_path (str): Base path for resolving relative image paths
        """
        soup = BeautifulSoup(html_string, 'lxml')
        
        # Create presentation
        self.prs = Presentation()
        self.prs.slide_width = self.slide_width
        self.prs.slide_height = self.slide_height
        
        # Extract and process content
        self._process_html_content(soup, base_path)
        
        # Save presentation
        self.prs.save(output_ppt_path)
        print(f"PowerPoint presentation saved to: {output_ppt_path}")


if __name__ == "__main__":
    import sys
    
    if len(sys.argv) < 3:
        print("Usage: python html_to_ppt_converter.py <input.html> <output.pptx>")
        sys.exit(1)
    
    input_file = sys.argv[1]
    output_file = sys.argv[2]
    
    if not os.path.exists(input_file):
        print(f"Error: Input file '{input_file}' not found.")
        sys.exit(1)
    
    converter = HTMLToPPTConverter()
    converter.convert(input_file, output_file)
