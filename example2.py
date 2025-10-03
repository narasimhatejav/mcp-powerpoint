# basic import
from mcp.server.fastmcp import FastMCP, Image
from mcp.server.fastmcp.prompts import base
from mcp.types import TextContent
from mcp import types
from PIL import Image as PILImage
import math
import sys
import pyautogui
import subprocess
import time
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.shapes import MSO_SHAPE
import tempfile

# instantiate an MCP server client
mcp = FastMCP("Calculator")

# Global state for PowerPoint automation
pptx_presentation = None
pptx_slide = None
pptx_temp_file = None
pptx_shape = None

# DEFINE TOOLS

#addition tool
@mcp.tool()
def add(a: int, b: int) -> int:
    """Add two numbers"""
    print("CALLED: add(a: int, b: int) -> int:")
    return int(a + b)

@mcp.tool()
def add_list(l: list) -> int:
    """Add all numbers in a list"""
    print("CALLED: add(l: list) -> int:")
    return sum(l)

# subtraction tool
@mcp.tool()
def subtract(a: int, b: int) -> int:
    """Subtract two numbers"""
    print("CALLED: subtract(a: int, b: int) -> int:")
    return int(a - b)

# multiplication tool
@mcp.tool()
def multiply(a: int, b: int) -> int:
    """Multiply two numbers"""
    print("CALLED: multiply(a: int, b: int) -> int:")
    return int(a * b)

#  division tool
@mcp.tool() 
def divide(a: int, b: int) -> float:
    """Divide two numbers"""
    print("CALLED: divide(a: int, b: int) -> float:")
    return float(a / b)

# power tool
@mcp.tool()
def power(a: int, b: int) -> int:
    """Power of two numbers"""
    print("CALLED: power(a: int, b: int) -> int:")
    return int(a ** b)

# square root tool
@mcp.tool()
def sqrt(a: int) -> float:
    """Square root of a number"""
    print("CALLED: sqrt(a: int) -> float:")
    return float(a ** 0.5)

# cube root tool
@mcp.tool()
def cbrt(a: int) -> float:
    """Cube root of a number"""
    print("CALLED: cbrt(a: int) -> float:")
    return float(a ** (1/3))

# factorial tool
@mcp.tool()
def factorial(a: int) -> int:
    """factorial of a number"""
    print("CALLED: factorial(a: int) -> int:")
    return int(math.factorial(a))

# log tool
@mcp.tool()
def log(a: int) -> float:
    """log of a number"""
    print("CALLED: log(a: int) -> float:")
    return float(math.log(a))

# remainder tool
@mcp.tool()
def remainder(a: int, b: int) -> int:
    """remainder of two numbers divison"""
    print("CALLED: remainder(a: int, b: int) -> int:")
    return int(a % b)

# sin tool
@mcp.tool()
def sin(a: int) -> float:
    """sin of a number"""
    print("CALLED: sin(a: int) -> float:")
    return float(math.sin(a))

# cos tool
@mcp.tool()
def cos(a: int) -> float:
    """cos of a number"""
    print("CALLED: cos(a: int) -> float:")
    return float(math.cos(a))

# tan tool
@mcp.tool()
def tan(a: int) -> float:
    """tan of a number"""
    print("CALLED: tan(a: int) -> float:")
    return float(math.tan(a))

# mine tool
@mcp.tool()
def mine(a: int, b: int) -> int:
    """special mining tool"""
    print("CALLED: mine(a: int, b: int) -> int:")
    return int(a - b - b)

@mcp.tool()
def create_thumbnail(image_path: str) -> Image:
    """Create a thumbnail from an image"""
    print("CALLED: create_thumbnail(image_path: str) -> Image:")
    img = PILImage.open(image_path)
    img.thumbnail((100, 100))
    return Image(data=img.tobytes(), format="png")

@mcp.tool()
def strings_to_chars_to_int(string: str) -> list[int]:
    """Return the ASCII values of the characters in a word"""
    print("CALLED: strings_to_chars_to_int(string: str) -> list[int]:")
    return [int(ord(char)) for char in string]

@mcp.tool()
def int_list_to_exponential_sum(int_list: list) -> float:
    """Return sum of exponentials of numbers in a list"""
    print("CALLED: int_list_to_exponential_sum(int_list: list) -> float:")
    return sum(math.exp(i) for i in int_list)

@mcp.tool()
def fibonacci_numbers(n: int) -> list:
    """Return the first n Fibonacci Numbers"""
    print("CALLED: fibonacci_numbers(n: int) -> list:")
    if n <= 0:
        return []
    fib_sequence = [0, 1]
    for _ in range(2, n):
        fib_sequence.append(fib_sequence[-1] + fib_sequence[-2])
    return fib_sequence[:n]


@mcp.tool()
async def draw_rectangle() -> dict:
    """Draw a rectangle in PowerPoint slide"""
    global pptx_presentation, pptx_slide, pptx_temp_file, pptx_shape
    try:
        if not pptx_presentation or not pptx_slide or not pptx_temp_file:
            return {
                "content": [
                    TextContent(
                        type="text",
                        text="PowerPoint is not open. Please call open_powerpoint first."
                    )
                ]
            }

        # Close PowerPoint
        subprocess.run(['osascript', '-e', 'tell application "Microsoft PowerPoint" to quit'])
        time.sleep(2)

        # Add rectangle shape to the slide
        left = Inches(2)
        top = Inches(2)
        width = Inches(4)
        height = Inches(2)

        pptx_shape = pptx_slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, width, height)

        # Save the updated presentation
        pptx_presentation.save(pptx_temp_file)

        # Reopen PowerPoint
        subprocess.Popen(['open', pptx_temp_file])
        time.sleep(3)

        return {
            "content": [
                TextContent(
                    type="text",
                    text="Rectangle added to PowerPoint slide (2 inches from top-left, 4x2 inches)"
                )
            ]
        }
    except Exception as e:
        return {
            "content": [
                TextContent(
                    type="text",
                    text=f"Error drawing rectangle: {str(e)}"
                )
            ]
        }

@mcp.tool()
async def add_text_in_powerpoint(text: str) -> dict:
    """Add text to the rectangle in PowerPoint"""
    global pptx_presentation, pptx_slide, pptx_temp_file, pptx_shape
    try:
        if not pptx_shape:
            return {
                "content": [
                    TextContent(
                        type="text",
                        text="Rectangle not found. Please call draw_rectangle first."
                    )
                ]
            }

        # Close PowerPoint
        subprocess.run(['osascript', '-e', 'tell application "Microsoft PowerPoint" to quit'])
        time.sleep(2)

        # Add text to the rectangle
        text_frame = pptx_shape.text_frame
        text_frame.text = text

        # Format the text
        paragraph = text_frame.paragraphs[0]
        paragraph.font.size = Pt(24)
        paragraph.font.bold = True

        # Save the updated presentation
        pptx_presentation.save(pptx_temp_file)

        # Reopen PowerPoint
        subprocess.Popen(['open', pptx_temp_file])
        time.sleep(3)

        return {
            "content": [
                TextContent(
                    type="text",
                    text=f"Text '{text}' added to rectangle in PowerPoint (24pt, bold)"
                )
            ]
        }
    except Exception as e:
        return {
            "content": [
                TextContent(
                    type="text",
                    text=f"Error adding text: {str(e)}"
                )
            ]
        }

@mcp.tool()
async def open_powerpoint() -> dict:
    """Open PowerPoint with a blank slide"""
    global pptx_presentation, pptx_slide, pptx_temp_file, pptx_shape
    try:
        # Create a new presentation
        pptx_presentation = Presentation()

        # Add a blank slide (layout index 6 is blank)
        blank_slide_layout = pptx_presentation.slide_layouts[6]
        pptx_slide = pptx_presentation.slides.add_slide(blank_slide_layout)

        # Create temporary file
        temp_file = tempfile.NamedTemporaryFile(suffix='.pptx', delete=False)
        pptx_temp_file = temp_file.name
        temp_file.close()

        # Save the presentation
        pptx_presentation.save(pptx_temp_file)

        # Open in PowerPoint
        subprocess.Popen(['open', pptx_temp_file])
        time.sleep(3)  # Wait for PowerPoint to open

        return {
            "content": [
                TextContent(
                    type="text",
                    text=f"PowerPoint opened with blank slide. File: {pptx_temp_file}"
                )
            ]
        }
    except Exception as e:
        return {
            "content": [
                TextContent(
                    type="text",
                    text=f"Error opening PowerPoint: {str(e)}"
                )
            ]
        }
# DEFINE RESOURCES

# Add a dynamic greeting resource
@mcp.resource("greeting://{name}")
def get_greeting(name: str) -> str:
    """Get a personalized greeting"""
    print("CALLED: get_greeting(name: str) -> str:")
    return f"Hello, {name}!"


# DEFINE AVAILABLE PROMPTS
@mcp.prompt()
def review_code(code: str) -> str:
    return f"Please review this code:\n\n{code}"
    print("CALLED: review_code(code: str) -> str:")


@mcp.prompt()
def debug_error(error: str) -> list[base.Message]:
    return [
        base.UserMessage("I'm seeing this error:"),
        base.UserMessage(error),
        base.AssistantMessage("I'll help debug that. What have you tried so far?"),
    ]

if __name__ == "__main__":
    # Check if running with mcp dev command
    print("STARTING")
    if len(sys.argv) > 1 and sys.argv[1] == "dev":
        mcp.run()  # Run without transport for dev server
    else:
        mcp.run(transport="stdio")  # Run with stdio for direct execution
