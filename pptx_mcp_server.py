#!/usr/bin/env python3
"""
PowerPoint MCP Server using python-pptx

This MCP server provides tools for creating, reading, and editing PowerPoint (.pptx) files.
It supports slide management, text manipulation, shape operations, and basic formatting.
"""

import asyncio
import logging
import os
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR, MSO_AUTO_SIZE
from pptx.enum.shapes import MSO_SHAPE
from pptx.dml.color import RGBColor
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE

from mcp.server.fastmcp import FastMCP
from mcp.server.session import ServerSession
from mcp.types import Resource, TextResourceContents, Tool

# Configure logging to stderr (important for MCP)
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(name)s - %(levelname)s - %(message)s',
    stream=sys.stderr
)
logger = logging.getLogger(__name__)

# Initialize FastMCP server
mcp = FastMCP("powerpoint-editor")

@mcp.tool()
async def create_presentation(
    filename: str,
    template_path: Optional[str] = None
) -> str:
    """
    Create a new PowerPoint presentation.
    
    Args:
        filename: Name of the output file (with .pptx extension)
        template_path: Optional path to an existing presentation to use as template
    
    Returns:
        Success message with file path
    """
    try:
        if template_path and os.path.exists(template_path):
            prs = Presentation(template_path)
            logger.info(f"Created presentation from template: {template_path}")
        else:
            prs = Presentation()
            logger.info("Created new blank presentation")
        
        # Ensure filename has .pptx extension
        if not filename.endswith('.pptx'):
            filename += '.pptx'
        
        prs.save(filename)
        return f"Successfully created presentation: {filename}"
    
    except Exception as e:
        logger.error(f"Error creating presentation: {e}")
        return f"Error creating presentation: {str(e)}"

@mcp.tool()
async def read_presentation_info(filename: str) -> str:
    """
    Read basic information about a PowerPoint presentation.
    
    Args:
        filename: Path to the .pptx file
    
    Returns:
        Presentation information including slide count and content overview
    """
    try:
        if not os.path.exists(filename):
            return f"Error: File {filename} not found"
        
        prs = Presentation(filename)
        info = {
            "filename": filename,
            "slide_count": len(prs.slides),
            "slide_layouts_count": len(prs.slide_layouts),
            "slides": []
        }
        
        for i, slide in enumerate(prs.slides):
            slide_info = {
                "slide_number": i + 1,
                "layout_name": slide.slide_layout.name if hasattr(slide.slide_layout, 'name') else f"Layout {i}",
                "shapes_count": len(slide.shapes),
                "text_content": []
            }
            
            # Extract text content from shapes
            for shape in slide.shapes:
                if shape.has_text_frame:
                    text_content = shape.text_frame.text.strip()
                    if text_content:
                        slide_info["text_content"].append(text_content)
            
            info["slides"].append(slide_info)
        
        # Format the output
        result = f"Presentation: {info['filename']}\n"
        result += f"Total slides: {info['slide_count']}\n"
        result += f"Available layouts: {info['slide_layouts_count']}\n\n"
        
        for slide in info["slides"]:
            result += f"Slide {slide['slide_number']} ({slide['layout_name']}):\n"
            result += f"  Shapes: {slide['shapes_count']}\n"
            if slide["text_content"]:
                result += "  Text content:\n"
                for text in slide["text_content"]:
                    result += f"    - {text[:100]}{'...' if len(text) > 100 else ''}\n"
            result += "\n"
        
        return result
    
    except Exception as e:
        logger.error(f"Error reading presentation: {e}")
        return f"Error reading presentation: {str(e)}"

@mcp.tool()
async def add_slide(
    filename: str,
    layout_index: int = 0,
    title: Optional[str] = None,
    content: Optional[str] = None
) -> str:
    """
    Add a new slide to an existing presentation.
    
    Args:
        filename: Path to the .pptx file
        layout_index: Index of the slide layout to use (0-8, default layouts)
        title: Optional title text for the slide
        content: Optional content text for the slide
    
    Returns:
        Success message
    """
    try:
        if not os.path.exists(filename):
            return f"Error: File {filename} not found"
        
        prs = Presentation(filename)
        
        # Ensure layout_index is valid
        if layout_index >= len(prs.slide_layouts):
            layout_index = 0
        
        slide_layout = prs.slide_layouts[layout_index]
        slide = prs.slides.add_slide(slide_layout)
        
        # Add title if provided
        if title and slide.shapes.title:
            slide.shapes.title.text = title
        
        # Add content if provided and slide has content placeholder
        if content:
            # Try to find content placeholder
            for placeholder in slide.placeholders:
                if placeholder.placeholder_format.idx == 1:  # Content placeholder
                    placeholder.text = content
                    break
            else:
                # If no content placeholder, add a text box
                left = Inches(1)
                top = Inches(2)
                width = Inches(8)
                height = Inches(4)
                textbox = slide.shapes.add_textbox(left, top, width, height)
                textbox.text_frame.text = content
        
        prs.save(filename)
        slide_number = len(prs.slides)
        return f"Successfully added slide {slide_number} to {filename}"
    
    except Exception as e:
        logger.error(f"Error adding slide: {e}")
        return f"Error adding slide: {str(e)}"

@mcp.tool()
async def edit_slide_text(
    filename: str,
    slide_number: int,
    shape_index: Optional[int] = None,
    new_text: str = "",
    target_type: str = "title"
) -> str:
    """
    Edit text content in a specific slide.
    
    Args:
        filename: Path to the .pptx file
        slide_number: Slide number (1-based)
        shape_index: Optional specific shape index to edit
        new_text: New text content
        target_type: Type of content to edit ('title', 'content', 'shape')
    
    Returns:
        Success message
    """
    try:
        if not os.path.exists(filename):
            return f"Error: File {filename} not found"
        
        prs = Presentation(filename)
        
        if slide_number < 1 or slide_number > len(prs.slides):
            return f"Error: Slide number {slide_number} is out of range (1-{len(prs.slides)})"
        
        slide = prs.slides[slide_number - 1]
        
        if target_type == "title" and slide.shapes.title:
            slide.shapes.title.text = new_text
        elif target_type == "content":
            # Find content placeholder
            for placeholder in slide.placeholders:
                if placeholder.placeholder_format.idx == 1:
                    placeholder.text = new_text
                    break
            else:
                return "Error: No content placeholder found on this slide"
        elif target_type == "shape" and shape_index is not None:
            if shape_index < 0 or shape_index >= len(slide.shapes):
                return f"Error: Shape index {shape_index} is out of range (0-{len(slide.shapes)-1})"
            
            shape = slide.shapes[shape_index]
            if shape.has_text_frame:
                shape.text_frame.text = new_text
            else:
                return f"Error: Shape at index {shape_index} does not have text"
        else:
            return "Error: Invalid target_type. Use 'title', 'content', or 'shape'"
        
        prs.save(filename)
        return f"Successfully updated {target_type} in slide {slide_number}"
    
    except Exception as e:
        logger.error(f"Error editing slide text: {e}")
        return f"Error editing slide text: {str(e)}"

@mcp.tool()
async def add_text_box(
    filename: str,
    slide_number: int,
    text: str,
    left: float = 1.0,
    top: float = 1.0,
    width: float = 6.0,
    height: float = 1.0,
    font_size: int = 18,
    font_name: str = "Calibri",
    bold: bool = False
) -> str:
    """
    Add a text box to a specific slide.
    
    Args:
        filename: Path to the .pptx file
        slide_number: Slide number (1-based)
        text: Text content for the text box
        left: Left position in inches
        top: Top position in inches
        width: Width in inches
        height: Height in inches
        font_size: Font size in points
        font_name: Font name
        bold: Whether text should be bold
    
    Returns:
        Success message
    """
    try:
        if not os.path.exists(filename):
            return f"Error: File {filename} not found"
        
        prs = Presentation(filename)
        
        if slide_number < 1 or slide_number > len(prs.slides):
            return f"Error: Slide number {slide_number} is out of range (1-{len(prs.slides)})"
        
        slide = prs.slides[slide_number - 1]
        
        # Add text box
        textbox = slide.shapes.add_textbox(
            Inches(left), Inches(top), Inches(width), Inches(height)
        )
        
        # Set text and formatting
        text_frame = textbox.text_frame
        text_frame.text = text
        
        # Format the text
        paragraph = text_frame.paragraphs[0]
        font = paragraph.font
        font.name = font_name
        font.size = Pt(font_size)
        font.bold = bold
        
        prs.save(filename)
        return f"Successfully added text box to slide {slide_number}"
    
    except Exception as e:
        logger.error(f"Error adding text box: {e}")
        return f"Error adding text box: {str(e)}"

@mcp.tool()
async def add_shape(
    filename: str,
    slide_number: int,
    shape_type: str = "rectangle",
    left: float = 1.0,
    top: float = 1.0,
    width: float = 2.0,
    height: float = 1.0,
    text: Optional[str] = None
) -> str:
    """
    Add a shape to a specific slide.
    
    Args:
        filename: Path to the .pptx file
        slide_number: Slide number (1-based)
        shape_type: Type of shape ('rectangle', 'oval', 'triangle')
        left: Left position in inches
        top: Top position in inches
        width: Width in inches
        height: Height in inches
        text: Optional text to add to the shape
    
    Returns:
        Success message
    """
    try:
        if not os.path.exists(filename):
            return f"Error: File {filename} not found"
        
        prs = Presentation(filename)
        
        if slide_number < 1 or slide_number > len(prs.slides):
            return f"Error: Slide number {slide_number} is out of range (1-{len(prs.slides)})"
        
        slide = prs.slides[slide_number - 1]
        
        # Map shape types to MSO_SHAPE constants
        shape_map = {
            "rectangle": MSO_SHAPE.RECTANGLE,
            "oval": MSO_SHAPE.OVAL,
            "triangle": MSO_SHAPE.ISOSCELES_TRIANGLE
        }
        
        if shape_type not in shape_map:
            return f"Error: Unsupported shape type. Use: {', '.join(shape_map.keys())}"
        
        # Add shape
        shape = slide.shapes.add_shape(
            shape_map[shape_type],
            Inches(left), Inches(top), Inches(width), Inches(height)
        )
        
        # Add text if provided
        if text and shape.has_text_frame:
            shape.text_frame.text = text
        
        prs.save(filename)
        return f"Successfully added {shape_type} to slide {slide_number}"
    
    except Exception as e:
        logger.error(f"Error adding shape: {e}")
        return f"Error adding shape: {str(e)}"

@mcp.tool()
async def add_image(
    filename: str,
    slide_number: int,
    image_path: str,
    left: float = 1.0,
    top: float = 1.0,
    width: Optional[float] = None,
    height: Optional[float] = None
) -> str:
    """
    Add an image to a specific slide.
    
    Args:
        filename: Path to the .pptx file
        slide_number: Slide number (1-based)
        image_path: Path to the image file
        left: Left position in inches
        top: Top position in inches
        width: Optional width in inches (maintains aspect ratio if not provided)
        height: Optional height in inches (maintains aspect ratio if not provided)
    
    Returns:
        Success message
    """
    try:
        if not os.path.exists(filename):
            return f"Error: File {filename} not found"
        
        if not os.path.exists(image_path):
            return f"Error: Image file {image_path} not found"
        
        prs = Presentation(filename)
        
        if slide_number < 1 or slide_number > len(prs.slides):
            return f"Error: Slide number {slide_number} is out of range (1-{len(prs.slides)})"
        
        slide = prs.slides[slide_number - 1]
        
        # Add image
        if width and height:
            slide.shapes.add_picture(
                image_path, Inches(left), Inches(top), Inches(width), Inches(height)
            )
        elif width:
            slide.shapes.add_picture(
                image_path, Inches(left), Inches(top), width=Inches(width)
            )
        elif height:
            slide.shapes.add_picture(
                image_path, Inches(left), Inches(top), height=Inches(height)
            )
        else:
            slide.shapes.add_picture(image_path, Inches(left), Inches(top))
        
        prs.save(filename)
        return f"Successfully added image {image_path} to slide {slide_number}"
    
    except Exception as e:
        logger.error(f"Error adding image: {e}")
        return f"Error adding image: {str(e)}"

@mcp.tool()
async def add_table(
    filename: str,
    slide_number: int,
    rows: int,
    cols: int,
    left: float = 1.0,
    top: float = 2.0,
    width: float = 8.0,
    height: float = 4.0
) -> str:
    """
    Add a table to a specific slide.
    
    Args:
        filename: Path to the .pptx file
        slide_number: Slide number (1-based)
        rows: Number of rows
        cols: Number of columns
        left: Left position in inches
        top: Top position in inches
        width: Width in inches
        height: Height in inches
    
    Returns:
        Success message
    """
    try:
        if not os.path.exists(filename):
            return f"Error: File {filename} not found"
        
        prs = Presentation(filename)
        
        if slide_number < 1 or slide_number > len(prs.slides):
            return f"Error: Slide number {slide_number} is out of range (1-{len(prs.slides)})"
        
        slide = prs.slides[slide_number - 1]
        
        # Add table
        table = slide.shapes.add_table(
            rows, cols, Inches(left), Inches(top), Inches(width), Inches(height)
        ).table
        
        # Set sample header content
        if rows > 0 and cols > 0:
            for col_idx in range(cols):
                table.cell(0, col_idx).text = f"Header {col_idx + 1}"
        
        prs.save(filename)
        return f"Successfully added {rows}x{cols} table to slide {slide_number}"
    
    except Exception as e:
        logger.error(f"Error adding table: {e}")
        return f"Error adding table: {str(e)}"

@mcp.tool()
async def update_table_cell(
    filename: str,
    slide_number: int,
    table_index: int,
    row: int,
    col: int,
    text: str
) -> str:
    """
    Update text in a specific table cell.
    
    Args:
        filename: Path to the .pptx file
        slide_number: Slide number (1-based)
        table_index: Index of the table on the slide (0-based)
        row: Row index (0-based)
        col: Column index (0-based)
        text: New text for the cell
    
    Returns:
        Success message
    """
    try:
        if not os.path.exists(filename):
            return f"Error: File {filename} not found"
        
        prs = Presentation(filename)
        
        if slide_number < 1 or slide_number > len(prs.slides):
            return f"Error: Slide number {slide_number} is out of range (1-{len(prs.slides)})"
        
        slide = prs.slides[slide_number - 1]
        
        # Find tables in the slide
        tables = [shape for shape in slide.shapes if shape.has_table]
        
        if table_index >= len(tables):
            return f"Error: Table index {table_index} not found. Slide has {len(tables)} tables."
        
        table = tables[table_index].table
        
        if row >= len(table.rows) or col >= len(table.columns):
            return f"Error: Cell ({row}, {col}) is out of bounds. Table is {len(table.rows)}x{len(table.columns)}"
        
        table.cell(row, col).text = text
        
        prs.save(filename)
        return f"Successfully updated table cell ({row}, {col}) in slide {slide_number}"
    
    except Exception as e:
        logger.error(f"Error updating table cell: {e}")
        return f"Error updating table cell: {str(e)}"

@mcp.tool()
async def delete_slide(filename: str, slide_number: int) -> str:
    """
    Delete a specific slide from the presentation.
    
    Args:
        filename: Path to the .pptx file
        slide_number: Slide number to delete (1-based)
    
    Returns:
        Success message
    """
    try:
        if not os.path.exists(filename):
            return f"Error: File {filename} not found"
        
        prs = Presentation(filename)
        
        if slide_number < 1 or slide_number > len(prs.slides):
            return f"Error: Slide number {slide_number} is out of range (1-{len(prs.slides)})"
        
        # Get slide reference
        slide = prs.slides[slide_number - 1]
        
        # Remove the slide
        slide_id = slide.slide_id
        prs.part.drop_rel(slide.part.partname)
        del prs.slides._sldIdLst[slide_number - 1]
        
        prs.save(filename)
        return f"Successfully deleted slide {slide_number} from {filename}"
    
    except Exception as e:
        logger.error(f"Error deleting slide: {e}")
        return f"Error deleting slide: {str(e)}"

@mcp.tool()
async def extract_text(filename: str) -> str:
    """
    Extract all text content from a PowerPoint presentation.
    
    Args:
        filename: Path to the .pptx file
    
    Returns:
        All text content from the presentation
    """
    try:
        if not os.path.exists(filename):
            return f"Error: File {filename} not found"
        
        prs = Presentation(filename)
        all_text = []
        
        for slide_num, slide in enumerate(prs.slides, 1):
            slide_text = f"=== SLIDE {slide_num} ===\n"
            
            for shape in slide.shapes:
                if shape.has_text_frame:
                    text = shape.text_frame.text.strip()
                    if text:
                        slide_text += f"{text}\n"
                elif shape.has_table:
                    slide_text += "\n[TABLE CONTENT]\n"
                    table = shape.table
                    for row in table.rows:
                        row_text = " | ".join(cell.text.strip() for cell in row.cells)
                        slide_text += f"{row_text}\n"
                    slide_text += "\n"
            
            all_text.append(slide_text)
        
        return "\n".join(all_text)
    
    except Exception as e:
        logger.error(f"Error extracting text: {e}")
        return f"Error extracting text: {str(e)}"

@mcp.resource("pptx://list")
async def list_pptx_files() -> Resource:
    """List all .pptx files in the current directory."""
    try:
        current_dir = Path.cwd()
        pptx_files = list(current_dir.glob("*.pptx"))
        
        content = "PowerPoint files in current directory:\n\n"
        if pptx_files:
            for file in pptx_files:
                content += f"- {file.name}\n"
        else:
            content += "No .pptx files found in current directory."
        
        return Resource(
            uri="pptx://list",
            name="PPTX Files List",
            description="List of PowerPoint files in current directory",
            mimeType="text/plain",
            contents=TextResourceContents(text=content)
        )
    
    except Exception as e:
        logger.error(f"Error listing PPTX files: {e}")
        return Resource(
            uri="pptx://list",
            name="PPTX Files List",
            description="Error listing files",
            mimeType="text/plain",
            contents=TextResourceContents(text=f"Error: {str(e)}")
        )

# Run the server
if __name__ == "__main__":
    import argparse
    
    parser = argparse.ArgumentParser(description="PowerPoint MCP Server")
    parser.add_argument("--stdio", action="store_true", help="Use stdio transport")
    args = parser.parse_args()
    
    if args.stdio:
        # Run with stdio transport for MCP
        mcp.run()
    else:
        # Run with HTTP transport for testing
        asyncio.run(mcp.run_http(host="localhost", port=8000))
