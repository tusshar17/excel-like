from fastapi import FastAPI, UploadFile, File, HTTPException
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import StreamingResponse
from pydantic import BaseModel
from typing import List, Dict, Any
import json
import io
import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from collections import defaultdict

app = FastAPI()

# Configure CORS
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)


class CellSelection(BaseModel):
    row: int
    col: int


class RestructureRequest(BaseModel):
    data: List[List[Any]]
    selected_cells: List[CellSelection]
    issue_type: str  # 'merge' or 'split'


class DownloadRequest(BaseModel):
    data: List[List[Any]]


def parse_textract_json(textract_data: Dict) -> List[List[str]]:
    """Parse AWS Textract JSON and extract tabular data"""
    try:
        # Handle different Textract JSON structures
        if "Blocks" in textract_data:
            blocks = textract_data["Blocks"]
        elif "blocks" in textract_data:
            blocks = textract_data["blocks"]
        else:
            # If it's already structured data, return as is
            if isinstance(textract_data, list) and all(
                isinstance(row, list) for row in textract_data
            ):
                return textract_data
            raise ValueError("Invalid Textract JSON structure")

        # Extract tables from blocks
        tables = []
        table_blocks = {}
        cell_blocks = {}

        for block in blocks:
            if block.get("BlockType") == "TABLE":
                table_blocks[block["Id"]] = block
            elif block.get("BlockType") == "CELL":
                cell_blocks[block["Id"]] = block

        # Process each table
        for table_id, table_block in table_blocks.items():
            # Get all cells for this table
            table_cells = defaultdict(dict)

            if "Relationships" in table_block:
                for relationship in table_block["Relationships"]:
                    if relationship["Type"] == "CHILD":
                        for cell_id in relationship["Ids"]:
                            if cell_id in cell_blocks:
                                cell = cell_blocks[cell_id]
                                row_idx = cell.get("RowIndex", 1) - 1
                                col_idx = cell.get("ColumnIndex", 1) - 1

                                # Extract text from cell
                                cell_text = ""
                                if "Relationships" in cell:
                                    for rel in cell["Relationships"]:
                                        if rel["Type"] == "CHILD":
                                            for word_id in rel["Ids"]:
                                                word_block = next(
                                                    (
                                                        b
                                                        for b in blocks
                                                        if b["Id"] == word_id
                                                    ),
                                                    None,
                                                )
                                                if (
                                                    word_block
                                                    and word_block.get("BlockType")
                                                    == "WORD"
                                                ):
                                                    cell_text += (
                                                        word_block.get("Text", "") + " "
                                                    )

                                table_cells[row_idx][col_idx] = cell_text.strip()

            # Convert to 2D array
            if table_cells:
                max_row = max(table_cells.keys())
                max_col = max(max(row.keys()) for row in table_cells.values() if row)

                table_array = []
                for r in range(max_row + 1):
                    row = []
                    for c in range(max_col + 1):
                        row.append(table_cells.get(r, {}).get(c, ""))
                    table_array.append(row)

                tables.append(table_array)

        # Return the first table or create a simple structure
        if tables:
            return tables[0]
        else:
            # Create a simple table from WORD blocks if no TABLE blocks found
            words = [b for b in blocks if b.get("BlockType") == "WORD"]
            if words:
                # Simple heuristic: group words by vertical position
                rows = defaultdict(list)
                for word in words:
                    if "Geometry" in word and "BoundingBox" in word["Geometry"]:
                        top = word["Geometry"]["BoundingBox"]["Top"]
                        row_key = round(top * 100)  # Group by position
                        rows[row_key].append(
                            (
                                word["Geometry"]["BoundingBox"]["Left"],
                                word.get("Text", ""),
                            )
                        )

                # Sort and build table
                table_array = []
                for row_key in sorted(rows.keys()):
                    row_words = sorted(rows[row_key], key=lambda x: x[0])
                    table_array.append([word[1] for word in row_words])

                return table_array if table_array else [["No data extracted"]]

            return [["No table data found"]]

    except Exception as e:
        raise ValueError(f"Failed to parse Textract JSON: {str(e)}")


def restructure_data(
    data: List[List[Any]], selected_cells: List[CellSelection], issue_type: str
) -> List[List[Any]]:
    """Restructure data based on reported issues"""
    if not selected_cells:
        return data

    # Get selection bounds
    rows = [cell.row for cell in selected_cells]
    cols = [cell.col for cell in selected_cells]
    min_row, max_row = min(rows), max(rows)
    min_col, max_col = min(cols), max(cols)

    new_data = [row[:] for row in data]  # Deep copy

    if issue_type == "merge":
        # Split merged cells by adding columns or rows
        if max_col == min_col:
            # Single column selected - split by adding a new column
            # Take the merged content and distribute it
            merged_content = []
            for r in range(min_row, max_row + 1):
                if min_col < len(data[r]):
                    merged_content.append(data[r][min_col])

            # Insert new column after the selected one
            for i, row in enumerate(new_data):
                if i >= min_row and i <= max_row:
                    # Split the content
                    original = row[min_col] if min_col < len(row) else ""
                    parts = str(original).split()
                    if len(parts) > 1:
                        mid = len(parts) // 2
                        row[min_col] = " ".join(parts[:mid])
                        row.insert(min_col + 1, " ".join(parts[mid:]))
                    else:
                        row.insert(min_col + 1, "")
                else:
                    row.insert(min_col + 1, "")

        elif max_row == min_row:
            # Single row selected - split by adding a new row
            if min_row < len(new_data):
                original_row = new_data[min_row][min_col : max_col + 1]
                # Create new row with split content
                new_row = [""] * len(new_data[min_row])
                for i in range(len(new_data[min_row])):
                    if i >= min_col and i <= max_col:
                        content = str(new_data[min_row][i]).split()
                        if len(content) > 1:
                            mid = len(content) // 2
                            new_data[min_row][i] = " ".join(content[:mid])
                            new_row[i] = " ".join(content[mid:])
                new_data.insert(min_row + 1, new_row)
        else:
            # Multiple cells - add both row and column
            for row in new_data:
                row.insert(min_col + 1, "")
            new_row = [""] * len(new_data[0])
            new_data.insert(min_row + 1, new_row)

    elif issue_type == "split":
        # Merge split cells
        if max_col > min_col and max_row > min_row:
            # Merge rectangular selection
            merged_content = []
            for r in range(min_row, max_row + 1):
                for c in range(min_col, max_col + 1):
                    if r < len(data) and c < len(data[r]):
                        content = str(data[r][c]).strip()
                        if content:
                            merged_content.append(content)

            merged_text = " ".join(merged_content)
            new_data[min_row][min_col] = merged_text

            # Clear other cells in selection
            for r in range(min_row, max_row + 1):
                for c in range(min_col, max_col + 1):
                    if not (r == min_row and c == min_col):
                        if r < len(new_data) and c < len(new_data[r]):
                            new_data[r][c] = ""

        elif max_col > min_col:
            # Merge row cells
            merged_content = []
            for c in range(min_col, max_col + 1):
                if min_row < len(data) and c < len(data[min_row]):
                    content = str(data[min_row][c]).strip()
                    if content:
                        merged_content.append(content)

            new_data[min_row][min_col] = " ".join(merged_content)
            for c in range(min_col + 1, max_col + 1):
                if c < len(new_data[min_row]):
                    new_data[min_row][c] = ""

        elif max_row > min_row:
            # Merge column cells
            merged_content = []
            for r in range(min_row, max_row + 1):
                if r < len(data) and min_col < len(data[r]):
                    content = str(data[r][min_col]).strip()
                    if content:
                        merged_content.append(content)

            new_data[min_row][min_col] = " ".join(merged_content)
            for r in range(min_row + 1, max_row + 1):
                if r < len(new_data) and min_col < len(new_data[r]):
                    new_data[r][min_col] = ""

    return new_data


def create_excel(data: List[List[Any]]) -> io.BytesIO:
    """Create Excel file from data"""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Data"

    # Add data with styling
    for i, row in enumerate(data, 1):
        for j, cell_value in enumerate(row, 1):
            cell = ws.cell(row=i, column=j, value=cell_value)
            cell.alignment = Alignment(
                horizontal="left", vertical="top", wrap_text=True
            )

            # Header styling
            if i == 1:
                cell.font = Font(bold=True)
                cell.fill = PatternFill(
                    start_color="CCE5FF", end_color="CCE5FF", fill_type="solid"
                )

    # Adjust column widths
    for column in ws.columns:
        max_length = 0
        column_letter = column[0].column_letter
        for cell in column:
            if cell.value:
                max_length = max(max_length, len(str(cell.value)))
        ws.column_dimensions[column_letter].width = min(max_length + 2, 50)

    # Save to BytesIO
    excel_file = io.BytesIO()
    wb.save(excel_file)
    excel_file.seek(0)
    return excel_file


@app.post("/upload")
async def upload_file(file: UploadFile = File(...)):
    """Upload and process Textract JSON"""
    try:
        contents = await file.read()
        textract_data = json.loads(contents)

        # Parse Textract JSON to table data
        table_data = parse_textract_json(textract_data)

        return {"data": table_data, "message": "File processed successfully"}

    except json.JSONDecodeError:
        raise HTTPException(status_code=400, detail="Invalid JSON file")
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))


@app.post("/restructure")
async def restructure(request: RestructureRequest):
    """Restructure data based on user input"""
    try:
        new_data = restructure_data(
            request.data, request.selected_cells, request.issue_type
        )
        return {"data": new_data, "message": "Data restructured successfully"}

    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))


@app.post("/download")
async def download_excel(request: DownloadRequest):
    """Generate and download Excel file"""
    try:
        excel_file = create_excel(request.data)

        return StreamingResponse(
            excel_file,
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            headers={
                "Content-Disposition": "attachment; filename=restructured_data.xlsx"
            },
        )

    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))


@app.get("/")
async def root():
    return {"message": "AWS Textract Excel Editor API"}


if __name__ == "__main__":
    import uvicorn

    uvicorn.run(app, host="0.0.0.0", port=8000)
