import os
import uuid
import pandas as pd
import qrcode
import io
import traceback
import re
import zipfile
import shutil
from typing import List, Union
from fastapi import FastAPI, File, UploadFile, Form, Request, Query
from fastapi.responses import HTMLResponse, StreamingResponse, Response, JSONResponse
from fastapi.templating import Jinja2Templates
from fastapi.background import BackgroundTasks

from PIL import Image as PILImage, ImageDraw, ImageFont


from docx import Document
from docx.shared import Inches

# For PDF generation
from reportlab.platypus import SimpleDocTemplate, Table, Image as ReportLabImage
from reportlab.lib import colors
from reportlab.lib.units import inch

app = FastAPI()
templates = Jinja2Templates(directory="templates")
TEMP_DIR = "temp_files"
FONT_DIR = "fonts"
os.makedirs(TEMP_DIR, exist_ok=True)
os.makedirs(FONT_DIR, exist_ok=True)




def read_datafile(file_path: str, nrows: int = None):
    """Reads a CSV or Excel file into a pandas DataFrame."""
    try:
        if file_path.endswith('.csv'):
            return pd.read_csv(file_path, nrows=nrows)
        else:
            return pd.read_excel(file_path, nrows=nrows)
    except Exception as e:
        raise ValueError(f"Error reading file: {e}")

def get_font(font_style: str, font_size: int, is_bold: bool):
    """Loads a font file, with a fallback to the default font."""
    font_name = f"{font_style}{'bd' if is_bold else ''}.ttf"
    font_path = os.path.join(FONT_DIR, font_name)
    try:
        if not os.path.exists(font_path):
            print(f"Error: Font file not found at '{font_path}'")
            raise IOError("Font file not found")
        return ImageFont.truetype(font_path, font_size)
    except IOError:
        print(f"Warning: Could not load font {font_name}. Falling back to default.")
        return ImageFont.load_default()

def parse_rgba_color(rgba_string: str):
    """Converts an 'rgba(r, g, b, a)' string to a tuple (r, g, b, a)."""
    try:
        parts = re.findall(r"[\d.]+", rgba_string)
        r, g, b = int(parts[0]), int(parts[1]), int(parts[2])
        a = int(float(parts[3]) * 255)
        return (r, g, b, a)
    except (IndexError, ValueError):
        return (255, 255, 255, 128)
        
def create_rounded_mask(size, radius):
    """Creates a rounded corner mask."""
    mask = PILImage.new('L', size, 0)
    draw = ImageDraw.Draw(mask)
    draw.rounded_rectangle((0, 0) + size, radius=radius, fill=255)
    return mask


def find_photo_path(row_data: pd.Series, id_column: str, photo_dir: str):
    """Finds the path to a profile photo based on the row data."""
    if not photo_dir or not os.path.exists(photo_dir):
        return None
        
    for col in ['photo', 'Photo', 'image', 'Image']:
        if col in row_data:
            filename = str(row_data[col])
            if not any(filename.lower().endswith(ext) for ext in ['.jpg', '.jpeg', '.png']):
                 for ext in ['.jpg', '.jpeg', '.png']:
                    photo_path = os.path.join(photo_dir, filename + ext)
                    if os.path.exists(photo_path):
                        return photo_path
            else:
                photo_path = os.path.join(photo_dir, filename)
                if os.path.exists(photo_path):
                    return photo_path

    id_filename = str(row_data[id_column])
    for ext in ['.jpg', '.jpeg', '.png']:
        photo_path = os.path.join(photo_dir, id_filename + ext)
        if os.path.exists(photo_path):
            return photo_path
            
    return None


def create_id_card_image(row_data: pd.Series, id_column: str, options: dict):
    """Generates a customizable ID card image based on provided options."""
    card_width, card_height = 400, 250
    bg_color = options.get("bg_color", "#ffffff")
    bg_image_path = options.get("bg_image_path")


    if bg_image_path and os.path.exists(bg_image_path):
        card = PILImage.open(bg_image_path).convert("RGBA")
        card = card.resize((card_width, card_height))
    else:
        card = PILImage.new('RGBA', (card_width, card_height), bg_color)

    layers = []

    if options.get("header_text"):
        layers.append({
            "type": "header_footer",
            "z_index": int(options.get("header_z_index", 1)),
            "text": options.get("header_text", ""),
            "bg_color": options.get("header_bg_color", "#000000"),
            "text_color": options.get("header_text_color", "#ffffff"),
            "y_pos": 0, "height": 30,
            "align": options.get("header_align", "left"),
        })

    # Footer Layer
    if options.get("footer_text"):
        layers.append({
            "type": "header_footer",
            "z_index": int(options.get("footer_z_index", 1)),
            "text": options.get("footer_text", ""),
            "bg_color": options.get("footer_bg_color", "#000000"),
            "text_color": options.get("footer_text_color", "#ffffff"),
            "y_pos": card_height - 25, "height": 25,
            "align": options.get("footer_align", "left"),
        })

    # Photo Layer
    photo_path = find_photo_path(row_data, id_column, options.get("photo_dir"))
    if photo_path:
        layers.append({
            "type": "photo",
            "z_index": int(options.get("photo_z_index", 2)),
            "path": photo_path,
            "size": (int(options.get("photo_size", 100)), int(options.get("photo_size", 100))),
            "pos": (int(options.get("photo_x", 20)), int(options.get("photo_y", 30))),
            "radius": int(options.get("photo_corner_radius", 0)),
        })

    # QR Code Layer
    layers.append({
        "type": "qr_code",
        "z_index": int(options.get("qr_z_index", 2)),
        "data": str(row_data[id_column]),
        "size": (int(options.get("qr_size", 120)), int(options.get("qr_size", 120))),
        "pos": (int(options.get("qr_x", 260)), int(options.get("qr_y", 110))),
        "radius": int(options.get("qr_corner_radius", 0)),
        "logo_path": options.get("qr_logo_path"),
    })
    
    font_bold_value = options.get("font_bold", "false")
    is_bold = font_bold_value if isinstance(font_bold_value, bool) else font_bold_value.lower() == "true"


    # Text Block Layer
    layers.append({
        "type": "text_block",
        "z_index": int(options.get("text_block_z_index", 3)),
        "pos": (int(options.get("text_block_x", 20)), int(options.get("text_block_y", 140))),
        "size": (int(options.get("text_block_width", 220)), int(options.get("text_block_height", 100))),
        "bg_color": parse_rgba_color(options.get("glass_box_color", "rgba(255,255,255,0.5)")),
        "radius": int(options.get("glass_box_corner_radius", 0)),
        "text_color": options.get("text_color", "#000000"),
        "align": options.get("text_block_align", "left"),
        "font_size": int(options.get("font_size", 14)),
        "font_style": options.get("font_style", "arial"),
        "font_bold": is_bold,
        "data_columns": options.get("data_columns", []),
    })

    # Sort layers by z_index
    layers.sort(key=lambda x: x["z_index"])

    # Draw layers
    for layer in layers:
        overlay = PILImage.new('RGBA', card.size, (255, 255, 255, 0))
        draw = ImageDraw.Draw(overlay)

        if layer["type"] == "header_footer":
            font = get_font(options.get("font_style", "arial"), 14, is_bold=True)
            draw.rectangle([0, layer["y_pos"], card_width, layer["y_pos"] + layer["height"]], fill=layer["bg_color"])
            
            text_width = draw.textlength(layer["text"], font=font)
            x_pos = 10
            if layer["align"] == "center":
                x_pos = (card_width - text_width) / 2
            elif layer["align"] == "right":
                x_pos = card_width - text_width - 10
            
            draw.text((x_pos, layer["y_pos"] + 5), layer["text"], font=font, fill=layer["text_color"])

        elif layer["type"] == "photo":
            try:
                pic = PILImage.open(layer["path"]).convert("RGBA").resize(layer["size"])
                if layer["radius"] > 0:
                    mask = create_rounded_mask(layer["size"], layer["radius"])
                    overlay.paste(pic, layer["pos"], mask)
                else:
                    overlay.paste(pic, layer["pos"])
            except Exception as e:
                print(f"Photo error: {e}")

        elif layer["type"] == "qr_code":
            qr = qrcode.QRCode(error_correction=qrcode.constants.ERROR_CORRECT_H)
            qr.add_data(layer["data"])
            qr.make(fit=True)
            qr_img = qr.make_image(fill_color="black", back_color="white").convert('RGBA').resize(layer["size"])
            
            if layer.get("logo_path") and os.path.exists(layer["logo_path"]):
                logo = PILImage.open(layer["logo_path"]).convert("RGBA")
                logo.thumbnail((layer["size"][0] // 4, layer["size"][1] // 4))
                logo_pos = ((qr_img.width - logo.width) // 2, (qr_img.height - logo.height) // 2)
                qr_img.paste(logo, logo_pos, logo)

            if layer["radius"] > 0:
                mask = create_rounded_mask(layer["size"], layer["radius"])
                overlay.paste(qr_img, layer["pos"], mask)
            else:
                overlay.paste(qr_img, layer["pos"])

        elif layer["type"] == "text_block":
            draw.rounded_rectangle(
                [layer["pos"], (layer["pos"][0] + layer["size"][0], layer["pos"][1] + layer["size"][1])],
                radius=layer["radius"], fill=layer["bg_color"]
            )
            
            font = get_font(layer["font_style"], layer["font_size"], is_bold=layer["font_bold"])
            y_offset = layer["pos"][1] + 5
            
            data_columns = layer["data_columns"]
            if isinstance(data_columns, str):
                data_columns = [data_columns]
            
            photo_column_names = ['photo', 'Photo', 'image', 'Image']
            columns_to_display = [col for col in data_columns if col not in photo_column_names]

            for col in columns_to_display:
                text = f"{col}: {row_data.get(col, '')}"
                text_width = draw.textlength(text, font=font)
                x_pos = layer["pos"][0] + 5
                if layer["align"] == "center":
                    x_pos = layer["pos"][0] + (layer["size"][0] - text_width) / 2
                elif layer["align"] == "right":
                    x_pos = layer["pos"][0] + layer["size"][0] - text_width - 5
                
                draw.text((x_pos, y_offset), text, font=font, fill=layer["text_color"])
                y_offset += layer["font_size"] + 5
        
        card = PILImage.alpha_composite(card, overlay)

    img_buffer = io.BytesIO()
    card.save(img_buffer, format='PNG')
    img_buffer.seek(0)
    return img_buffer


def create_pdf_document(df: pd.DataFrame, id_column: str, options: dict):
    buffer = io.BytesIO()
    doc = SimpleDocTemplate(buffer, pagesize=(8.5 * inch, 11 * inch),
                            leftMargin=0.5*inch, rightMargin=0.5*inch,
                            topMargin=0.5*inch, bottomMargin=0.5*inch)
    
    id_cards = [ReportLabImage(create_id_card_image(row, id_column, options), width=3.5*inch, height=2.1*inch)
                for _, row in df.iterrows()]
    
    grid_data = [id_cards[i:i+2] for i in range(0, len(id_cards), 2)]
    if grid_data:
        table = Table(grid_data, colWidths=[3.75*inch, 3.75*inch])
        table.setStyle([('PADDING', (0,0), (-1,-1), 12)])
        doc.build([table])
        
    buffer.seek(0)
    return buffer

def create_word_document(df: pd.DataFrame, id_column: str, options: dict):
    document = Document()
    for section in document.sections:
        section.top_margin = section.bottom_margin = section.left_margin = section.right_margin = Inches(0.5)

    table = document.add_table(rows=0, cols=2)
    for col in table.columns: col.width = Inches(3.75)

    for i, (_, row_data) in enumerate(df.iterrows()):
        if i % 2 == 0: row_cells = table.add_row().cells
        p = row_cells[i % 2].paragraphs[0]
        p.clear()
        run = p.add_run()
        run.add_picture(create_id_card_image(row_data, id_column, options), width=Inches(3.5))

    buffer = io.BytesIO()
    document.save(buffer)
    buffer.seek(0)
    return buffer

def cleanup_path(path: str):
    """Safely removes a file or a directory."""
    if not os.path.exists(path):
        return
    try:
        if os.path.isdir(path):
            shutil.rmtree(path)
        else:
            os.remove(path)
    except Exception as e:
        print(f"Error during cleanup of {path}: {e}")

# --- API Endpoints ---

@app.get("/", response_class=HTMLResponse)
async def read_root(request: Request):
    return templates.TemplateResponse("index.html", {"request": request})

@app.post("/upload", response_class=HTMLResponse)
async def handle_upload(request: Request, file: UploadFile = File(...)):
    temp_filename = f"{uuid.uuid4()}_{file.filename}"
    file_path = os.path.join(TEMP_DIR, temp_filename)
    with open(file_path, "wb") as buffer: buffer.write(await file.read())
    
    try:
        df = read_datafile(file_path)
        return templates.TemplateResponse("select_column.html", {
            "request": request, "columns": df.columns.tolist(), "file_path": file_path
        })
    except Exception as e:
        cleanup_path(file_path)
        return HTMLResponse(content=f"<h3>Error processing file</h3><p>{e}</p>", status_code=400)

@app.post("/configure", response_class=HTMLResponse)
async def configure_template(request: Request, file_path: str = Form(...), id_column: str = Form(...)):
    """Display the template customization page."""
    df = read_datafile(file_path)
    return templates.TemplateResponse("configure_template.html", {
        "request": request,
        "file_path": file_path,
        "id_column": id_column,
        "columns": df.columns.tolist()
    })

@app.post("/upload-logo")
async def upload_logo(file: UploadFile = File(...)):
    """Handles logo image uploads."""
    temp_filename = f"logo_{uuid.uuid4()}_{file.filename}"
    file_path = os.path.join(TEMP_DIR, temp_filename)
    with open(file_path, "wb") as buffer:
        buffer.write(await file.read())
    return {"file_path": file_path}

@app.post("/upload-bg")
async def upload_bg_image(file: UploadFile = File(...)):
    """Handles background image uploads."""
    temp_filename = f"bg_{uuid.uuid4()}_{file.filename}"
    file_path = os.path.join(TEMP_DIR, temp_filename)
    with open(file_path, "wb") as buffer:
        buffer.write(await file.read())
    return {"file_path": file_path}

@app.post("/upload-photos")
async def upload_photos(file: UploadFile = File(...)):
    """Handles the upload and extraction of a zip file of photos."""
    if not file.filename.endswith('.zip'):
        return JSONResponse(status_code=400, content={"message": "Please upload a zip file."})

    upload_id = str(uuid.uuid4())
    photo_dir = os.path.join(TEMP_DIR, upload_id)
    os.makedirs(photo_dir)

    temp_zip_path = os.path.join(TEMP_DIR, f"{upload_id}.zip")
    with open(temp_zip_path, "wb") as buffer:
        buffer.write(await file.read())

    try:
        with zipfile.ZipFile(temp_zip_path, 'r') as zip_ref:
            zip_ref.extractall(photo_dir)
        cleanup_path(temp_zip_path)
        return {"photo_dir": photo_dir}
    except zipfile.BadZipFile:
        cleanup_path(temp_zip_path)
        cleanup_path(photo_dir)
        return JSONResponse(status_code=400, content={"message": "Invalid zip file."})


@app.get("/preview")
async def generate_preview(
    request: Request,
    file_path: str = Query(...),
    id_column: str = Query(...),
    bg_image_path: str = Query(None),
    photo_dir: str = Query(None),
    qr_logo_path: str = Query(None),
    header_z_index: int = Query(1),
    footer_z_index: int = Query(1),
    photo_z_index: int = Query(2),
    qr_z_index: int = Query(2),
    text_block_z_index: int = Query(3),
    header_text: str = Query(""),
    header_bg_color: str = Query("#000000"),
    header_text_color: str = Query("#ffffff"),
    header_align: str = Query("left"),
    footer_text: str = Query(""),
    footer_bg_color: str = Query("#000000"),
    footer_text_color: str = Query("#ffffff"),
    footer_align: str = Query("left"),
    qr_size: int = Query(120),
    qr_x: int = Query(260),
    qr_y: int = Query(110),
    qr_corner_radius: int = Query(0),
    photo_size: int = Query(100),
    photo_x: int = Query(20),
    photo_y: int = Query(30),
    photo_corner_radius: int = Query(0),
    text_block_width: int = Query(220),
    text_block_height: int = Query(100),
    text_block_x: int = Query(20),
    text_block_y: int = Query(140),
    glass_box_color: str = Query("rgba(255, 255, 255, 0.5)"),
    glass_box_corner_radius: int = Query(10),
    text_block_align: str = Query("left"),
    data_columns: List[str] = Query([]),
    bg_color: str = Query("#ffffff"),
    font_size: int = Query(14),
    font_style: str = Query("arial"),
    font_bold: bool = Query(False),
    text_color: str = Query("#000000"),
):
    """Generate a single ID card image for live preview."""
    try:
        df_first_row = read_datafile(file_path, nrows=1)
        if df_first_row.empty:
            return Response(content="Cannot generate preview from empty file.", status_code=400)
        
        options = {
            "file_path": file_path, "id_column": id_column, "bg_image_path": bg_image_path,
            "photo_dir": photo_dir, "qr_logo_path": qr_logo_path, "header_z_index": header_z_index,
            "footer_z_index": footer_z_index, "photo_z_index": photo_z_index, "qr_z_index": qr_z_index,
            "text_block_z_index": text_block_z_index, "header_text": header_text,
            "header_bg_color": header_bg_color, "header_text_color": header_text_color,
            "header_align": header_align, "footer_text": footer_text, "footer_bg_color": footer_bg_color,
            "footer_text_color": footer_text_color, "footer_align": footer_align, "qr_size": qr_size,
            "qr_x": qr_x, "qr_y": qr_y, "qr_corner_radius": qr_corner_radius, "photo_size": photo_size,
            "photo_x": photo_x, "photo_y": photo_y, "photo_corner_radius": photo_corner_radius,
            "text_block_width": text_block_width, "text_block_height": text_block_height,
            "text_block_x": text_block_x, "text_block_y": text_block_y, "glass_box_color": glass_box_color,
            "glass_box_corner_radius": glass_box_corner_radius, "text_block_align": text_block_align,
            "data_columns": data_columns, "bg_color": bg_color, "font_size": font_size,
            "font_style": font_style, "font_bold": font_bold, "text_color": text_color,
        }

        img_buffer = create_id_card_image(df_first_row.iloc[0], id_column, options)
        return Response(content=img_buffer.getvalue(), media_type="image/png")
    except Exception as e:
        print("--- ERROR IN /preview ---")
        traceback.print_exc()
        print("--- END ERROR ---")
        return Response(content=f"An unexpected error occurred: {e}", status_code=500)


@app.post("/generate")
async def generate_document(
    background_tasks: BackgroundTasks,
    request: Request,
):
    """Generate the final document with the custom template."""
    form_data = await request.form()
    options = dict(form_data)
    
    # ** THE FIX IS HERE HAHAHAHA**
    options['data_columns'] = form_data.getlist('data_columns')
    
    file_path = options.get("file_path")
    id_column = options.get("id_column")
    output_format = options.get("output_format")

    if not file_path or not os.path.exists(file_path):
        return HTMLResponse(content="File not found or session expired.", status_code=404)

    # Cleanup tasks
    background_tasks.add_task(cleanup_path, file_path)
    for key in ["bg_image_path", "photo_dir", "qr_logo_path"]:
        path = options.get(key)
        if path and os.path.exists(path):
            background_tasks.add_task(cleanup_path, path)
    
    try:
        df = read_datafile(file_path)
        if output_format == "pdf":
            buffer = create_pdf_document(df, id_column, options)
            media_type, filename = "application/pdf", "qrcodes.pdf"
        elif output_format == "docx":
            buffer = create_word_document(df, id_column, options)
            media_type, filename = "application/vnd.openxmlformats-officedocument.wordprocessingml.document", "qrcodes.docx"
        else:
            return HTMLResponse(content="Invalid output format.", status_code=400)
            
        return StreamingResponse(buffer, media_type=media_type, headers={"Content-Disposition": f"attachment; filename={filename}"})
    except Exception as e:
        return HTMLResponse(content=f"<h3>An error occurred</h3><p>{e}</p>", status_code=500)