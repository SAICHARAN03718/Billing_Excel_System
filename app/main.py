from fastapi import FastAPI, File, UploadFile, Form, HTTPException, Request
from fastapi.responses import HTMLResponse, FileResponse, RedirectResponse
from fastapi.templating import Jinja2Templates
from fastapi.staticfiles import StaticFiles
import os
import shutil
from datetime import datetime
import logging
from typing import List, Dict, Any
import pandas as pd
import uuid

from app.models import BillingRequest, BillingRow, RecipientAddress, BillingResponse
from app.services.excel_processor import ExcelProcessor
from app.services.gemini_service import GeminiService
from app.services.billing_generator import BillingGenerator

# Configure logging
logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)

# Temporary storage for preview data (in production, use Redis or database)
preview_storage: Dict[str, Dict[str, Any]] = {}

# Create FastAPI app
app = FastAPI(
    title="Excel Billing Automation System",
    description="Automate billing template population from master data using AI",
    version="1.0.0"
)

# Create directories
os.makedirs("uploads", exist_ok=True)
os.makedirs("outputs", exist_ok=True)
os.makedirs("static", exist_ok=True)
os.makedirs("app/templates", exist_ok=True)

# Mount static files
app.mount("/static", StaticFiles(directory="static"), name="static")

# Initialize templates
templates = Jinja2Templates(directory="app/templates")

# Initialize services
excel_processor = ExcelProcessor()
gemini_service = GeminiService()
billing_generator = BillingGenerator()

@app.get("/", response_class=HTMLResponse)
async def upload_form(request: Request):
    """Main upload form page"""
    return templates.TemplateResponse("index.html", {"request": request})

@app.post("/upload")
async def process_billing(
    request: Request,
    master_file: UploadFile = File(...),
    from_date: str = Form(...),
    to_date: str = Form(...),
    recipient_address: str = Form(...),
    delivery_month: str = Form(...),
    freight_rate: float = Form(...),
    client_invoice_date: str = Form(...)
):
    """Process the uploaded master data and generate billing template"""
    try:
        # Validate file
        if not master_file.filename or not master_file.filename.endswith(('.xlsx', '.xls')):
            raise HTTPException(status_code=400, detail="Please upload an Excel file (.xlsx or .xls)")
        
        # Save uploaded file
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        upload_filename = f"master_data_{timestamp}.xlsx"
        upload_path = os.path.join("uploads", upload_filename)
        
        with open(upload_path, "wb") as buffer:
            shutil.copyfileobj(master_file.file, buffer)
        
        logger.info(f"File uploaded: {upload_filename}")
        
        # Debug: Log the received recipient_address
        logger.info(f"Received recipient_address: '{recipient_address}'")
        
        # Normalize line endings (convert \r\n to \n) before matching enum
        normalized_address = recipient_address.replace('\r\n', '\n')
        logger.info(f"Normalized address: '{normalized_address}'")
        
        # Convert recipient address string to enum
        try:
            recipient_addr = RecipientAddress(normalized_address)
            logger.info(f"Mapped to enum: {recipient_addr}")
        except ValueError as e:
            logger.warning(f"Failed to map address, using default: {e}")
            recipient_addr = RecipientAddress.ADDRESS_1
        
        # Map address to city for template display
        address_to_city = {
            RecipientAddress.ADDRESS_1: "Bangalore",    # 1st address -> Show as Bangalore in template
            RecipientAddress.ADDRESS_2: "Palladam",     # 2nd address -> Palladam
            RecipientAddress.ADDRESS_3: "Saligramam"    # 3rd address -> Saligramam
        }
        
        # Map address to city for data filtering (what to look for in data)
        address_to_filter_city = {
            RecipientAddress.ADDRESS_1: "Nelimangala",  # 1st address -> Filter by Nelimangala data
            RecipientAddress.ADDRESS_2: "Palladam",     # 2nd address -> Filter by Palladam data
            RecipientAddress.ADDRESS_3: "Saligramam"    # 3rd address -> Filter by Saligramam data
        }
        city = address_to_city[recipient_addr]  # For template display
        filter_city = address_to_filter_city[recipient_addr]  # For data filtering
        
        logger.info(f"Template city: '{city}', Filter city: '{filter_city}'")
        
        # Read and process master data
        df = await excel_processor.read_master_data(upload_path)
        
        # Validate data structure
        excel_processor.validate_data_structure(df)
        
        # Filter data by criteria
        filtered_df = excel_processor.filter_data_by_criteria(df, from_date, to_date, filter_city, client_invoice_date)
        
        if filtered_df.empty:
            return templates.TemplateResponse("result.html", {
                "request": request,
                "success": False,
                "message": "No data found for the specified criteria.",
                "total_rows": 0
            })
        
        # Handle split values
        processed_df = excel_processor.handle_split_values(filtered_df)
        
        # Extract freight bill number using client invoice date
        freight_bill_number = excel_processor.extract_freight_bill_number(df, client_invoice_date)
        
        # Convert to billing rows with proper split handling
        billing_rows = []
        current_sl_no = 1
        
        # Group processed rows by original shipment (before split)
        # We'll track which rows are from the same original shipment
        for idx, row in processed_df.iterrows():
            gross_weight = float(row['Weight'])
            weight_kg = gross_weight * 1000
            freight_amount = gross_weight * freight_rate
            
            # Determine if this is a split row (TotalQty = 0 indicates subsequent split row)
            is_split_row = row['TotalQty'] == 0
            
            billing_row = BillingRow(
                sl_no=current_sl_no if not is_split_row else 0,  # 0 for split rows (will be blank)
                invoice_date=row['InvoiceDate'],
                ship_to_party_name="VARUN BEVERAGES",
                city=city.upper(),  # Make city CAPS
                delivery_no=str(row['LoadId']).upper(),
                invoice_no=str(row['TripID']).upper(),
                shipment_no="",
                truck_no=str(row['VehicleNumber']).upper(),
                jk_lr_no=str(row['LrNumber']).upper(),
                gst_inv_no=str(row['InvoiceNumber']).upper(),
                truck_type=str(row['ClientTruckType']).upper(),
                del_qty=int(row['TotalQty']) if not is_split_row else 0,
                gross_wt=gross_weight if not is_split_row else 0,
                weight=weight_kg if not is_split_row else 0,
                freight_rate=freight_rate if not is_split_row else 0,
                freight_amt=freight_amount if not is_split_row else 0,
                fg_rm="FG",
                remarks="",
                is_split_row=is_split_row
            )
            billing_rows.append(billing_row)
            
            # Only increment serial number for non-split rows
            if not is_split_row:
                current_sl_no += 1
        
        # Determine distributor code for SRICITY address
        distributor_code = "163638" if recipient_addr == RecipientAddress.ADDRESS_3 else ""
        
        # Update distributor_code in billing rows
        for billing_row in billing_rows:
            billing_row.distributor_code = distributor_code

        # Generate a unique session ID for this preview
        session_id = str(uuid.uuid4())
        
        # Store preview data in temporary storage
        preview_storage[session_id] = {
            "billing_rows": billing_rows,
            "recipient_address": recipient_addr,
            "delivery_month": delivery_month,
            "freight_bill_number": freight_bill_number,
            "form_data": {
                "from_date": from_date,
                "to_date": to_date,
                "city": city,
                "freight_rate": freight_rate,
                "client_invoice_date": client_invoice_date
            }
        }
        
        # Clean up uploaded file
        os.remove(upload_path)
        
        logger.info(f"Data processed successfully, redirecting to preview")
        
        # Redirect to preview page
        return RedirectResponse(url=f"/preview/{session_id}", status_code=303)
        
    except Exception as e:
        logger.error(f"Error processing billing: {str(e)}")
        return templates.TemplateResponse("result.html", {
            "request": request,
            "success": False,
            "message": f"Error processing billing: {str(e)}",
            "total_rows": 0
        })

@app.get("/download/{filename}")
async def download_file(filename: str):
    """Download generated billing file"""
    file_path = os.path.join("outputs", filename)
    if os.path.exists(file_path):
        return FileResponse(
            path=file_path,
            filename=filename,
            media_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        )
    else:
        raise HTTPException(status_code=404, detail="File not found")

@app.get("/health")
async def health_check():
    """Health check endpoint"""
    return {"status": "healthy", "timestamp": datetime.now().isoformat()}

@app.get("/preview/{session_id}", response_class=HTMLResponse)
async def preview_data(request: Request, session_id: str):
    """Preview the extracted data before generating Excel"""
    try:
        # Get data from temporary storage
        if session_id not in preview_storage:
            raise HTTPException(status_code=404, detail="Preview session not found or expired")
        
        data = preview_storage[session_id]
        billing_rows = data["billing_rows"]
        form_data = data["form_data"]
        recipient_address = data["recipient_address"]
        
        # Calculate totals
        if recipient_address == RecipientAddress.ADDRESS_3:  # Saligramam/SRICITY
            total_amount = sum(row.freight_rate for row in billing_rows if not row.is_split_row)
        else:  # Other addresses
            total_amount = sum(row.freight_amt for row in billing_rows if not row.is_split_row)
        
        # Prepare preview data (first 10 rows for display)
        preview_rows = billing_rows[:10]
        
        # Determine if distributor code column should be shown
        include_distributor_code = (recipient_address == RecipientAddress.ADDRESS_3)
        
        # Prepare column headers based on address
        if include_distributor_code:
            column_headers = [
                'Sl.No', 'Invoice Date', 'Ship To Party Name', 'City', 'Distributor Code', 'Delivery No', 'Invoice No',
                'Shipment No', 'Truck No', 'Truck Type', 'JK Lr NO', 'Gross WT', 'GST Inv.No',
                'Del Qty', 'Freight Rate per (Rs.)', 'Value of Supply', 'FG/RM', 'REMARKS'
            ]
        else:
            column_headers = [
                'Sl.No', 'Invoice Date', 'Ship To Party Name', 'City', 'Delivery No', 'Invoice No',
                'Shipment No', 'Truck No', 'Truck Type', 'JK Lr NO', 'Gross WT', 'GST Inv.No',
                'Del Qty', 'Freight Rate per (Rs.)', 'Freight Amt (Rs.)', 'FG/RM', 'REMARKS'
            ]
        
        return templates.TemplateResponse("preview.html", {
            "request": request,
            "session_id": session_id,
            "billing_rows": preview_rows,
            "column_headers": column_headers,
            "include_distributor_code": include_distributor_code,
            "total_rows": len(billing_rows),
            "total_amount": round(total_amount, 2),
            "form_data": form_data,
            "recipient_address": recipient_address.value,
            "delivery_month": data["delivery_month"],
            "freight_bill_number": data["freight_bill_number"]
        })
        
    except Exception as e:
        logger.error(f"Error in preview: {str(e)}")
        raise HTTPException(status_code=500, detail=f"Error generating preview: {str(e)}")

@app.post("/generate/{session_id}")
async def generate_excel(request: Request, session_id: str):
    """Generate the final Excel file after preview confirmation"""
    try:
        # Get data from temporary storage
        if session_id not in preview_storage:
            raise HTTPException(status_code=404, detail="Session not found or expired")
        
        data = preview_storage[session_id]
        billing_rows = data["billing_rows"]
        recipient_address = data["recipient_address"]
        delivery_month = data["delivery_month"]
        freight_bill_number = data["freight_bill_number"]
        
        # Generate billing Excel
        output_filename = billing_generator.generate_billing_excel(
            billing_data=billing_rows,
            recipient_address=recipient_address,
            delivery_month=delivery_month,
            freight_bill_number=freight_bill_number
        )
        
        # Calculate total amount
        if recipient_address == RecipientAddress.ADDRESS_3:  # Saligramam/SRICITY
            total_amount = sum(row.freight_rate for row in billing_rows if not row.is_split_row)
        else:  # Other addresses
            total_amount = sum(row.freight_amt for row in billing_rows if not row.is_split_row)
        
        # Clean up preview data
        del preview_storage[session_id]
        
        logger.info(f"Billing generation completed: {output_filename}")
        
        return templates.TemplateResponse("result.html", {
            "request": request,
            "success": True,
            "message": "Billing template generated successfully!",
            "filename": output_filename,
            "total_rows": len(billing_rows),
            "total_amount": round(total_amount, 2)
        })
        
    except Exception as e:
        logger.error(f"Error generating Excel: {str(e)}")
        return templates.TemplateResponse("result.html", {
            "request": request,
            "success": False,
            "message": f"Error generating Excel: {str(e)}",
            "total_rows": 0
        })

if __name__ == "__main__":
    import uvicorn
    uvicorn.run(app, host="0.0.0.0", port=8000)
