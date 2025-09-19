import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils.dataframe import dataframe_to_rows
from datetime import datetime
import os
from typing import List, Dict, Any, Optional
import logging
from num2words import num2words
from app.models import BillingRow, RecipientAddress

logger = logging.getLogger(__name__)

class BillingGenerator:
    def __init__(self):
        self.output_dir = "outputs"
        os.makedirs(self.output_dir, exist_ok=True)
    
    def generate_billing_excel(self, 
                             billing_data: List[BillingRow], 
                             recipient_address: RecipientAddress,
                             delivery_month: str,
                             freight_bill_number: str,
                             bill_date: Optional[str] = None) -> str:
        """Generate the billing Excel file with proper formatting"""
        try:
            if bill_date is None:
                bill_date = datetime.now().strftime("%d/%m/%Y")
            
            # Create workbook and worksheet
            wb = Workbook()
            ws = wb.active
            if ws is not None:
                ws.title = "Tax Invoice"
            
            # Set up the header
            self._create_header(ws, recipient_address, delivery_month, freight_bill_number, bill_date)
            
            # Create the data table
            self._create_data_table(ws, billing_data, recipient_address)
            
            # Add calculations at the bottom
            self._add_calculations(ws, billing_data, len(billing_data) + 15, recipient_address)
            
            # Apply formatting
            self._apply_formatting(ws)
            
            # Generate filename with timestamp
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            filename = f"billing_invoice_{timestamp}.xlsx"
            filepath = os.path.join(self.output_dir, filename)
            
            # Save the file
            wb.save(filepath)
            logger.info(f"Billing Excel generated: {filename}")
            
            return filename
            
        except Exception as e:
            logger.error(f"Error generating billing Excel: {str(e)}")
            raise Exception(f"Failed to generate billing Excel: {str(e)}")
    
    def _create_header(self, ws, recipient_address: RecipientAddress, delivery_month: str, 
                      freight_bill_number: str, bill_date: str):
        """Create the header section of the invoice"""
        
        # Title
        ws.merge_cells('A1:S1')
        ws['A1'] = 'TAX INVOICE/INVOICE/BILL OF SUPPLY'
        ws['A1'].font = Font(bold=True, size=14)
        ws['A1'].alignment = Alignment(horizontal='center')
        
        # Company details
        ws.merge_cells('A2:S2')
        ws['A2'] = 'Quickfly Supply chain Solutions Pvt Ltd'
        ws['A2'].font = Font(bold=True, size=12)
        ws['A2'].alignment = Alignment(horizontal='center')
        
        ws.merge_cells('A3:S3')
        ws['A3'] = 'D.No 7-5-11, Plot No 44, Pandurangapuram Beach Road,Visakhapatnam 530003'
        ws['A3'].alignment = Alignment(horizontal='center')
        
        ws.merge_cells('A4:S4')
        ws['A4'] = 'Tel: 9866162160,7036660712, Email: armanager@jklogistics.in'
        ws['A4'].alignment = Alignment(horizontal='center')
        
        # Service recipient details
        ws['A6'] = 'NAME OF SERVICE RECIPIENT'
        ws['B6'] = 'VARUN BEVERAGES LTD.,'
        ws['P6'] = 'TRANSPORTER PAN'
        ws['Q6'] = 'AAACCQ5559Q'
        
        ws['A7'] = 'RECIPIENT ADDRESS'
        ws['B7'] = recipient_address.value
        ws['P7'] = 'GSTIN NO.'
        ws['Q7'] = '37AAACCQ5559QZJ'
        
        ws['A8'] = 'RECIPIENT GSTIN NO.'
        ws['B8'] = '29AAACV2678LZZP'
        ws['P8'] = 'TRANSPORT VENDOR CODE'
        ws['Q8'] = '4008842'
        
        ws['A9'] = 'WHETHER TAX IS PAYABLE ON REVERSE CHARGE BASIS'
        ws['B9'] = 'NO'
        ws['P9'] = 'DELIVERY MONTH'
        ws['Q9'] = delivery_month
        
        ws['A10'] = 'DESCRIPTION OF SERVICE'
        ws['B10'] = 'ROAD TRANSPORT SERVICE OF GOODS'
        ws['P10'] = 'FREIGHT BILL NO.'
        ws['Q10'] = freight_bill_number
        
        ws['A11'] = 'SAC CODE'
        ws['B11'] = '996511'
        ws['P11'] = 'BILL DATE'
        ws['Q11'] = bill_date
    
    def _create_data_table(self, ws, billing_data: List[BillingRow], recipient_address: RecipientAddress):
        """Create the data table with headers"""
        
        # Determine if we need Distributor Code column (only for SRICITY address)
        include_distributor_code = (recipient_address == RecipientAddress.ADDRESS_3)
        
        # Table headers - conditional based on address
        if include_distributor_code:
            headers = [
                'Sl.No', 'Invoice Date', 'Ship To Party Name', 'City', 'Distributor Code', 'Delivery No', 'Invoice No',
                'Shipment No', 'Truck No', 'Truck Type', 'JK Lr NO', 'Gross WT', 'GST Inv.No',
                'Del Qty', 'Freight Rate per (Rs.)', 'Value of Supply', 'FG/RM', 'REMARKS'
            ]
        else:
            headers = [
                'Sl.No', 'Invoice Date', 'Ship To Party Name', 'City', 'Delivery No', 'Invoice No',
                'Shipment No', 'Truck No', 'Truck Type', 'JK Lr NO', 'Gross WT', 'GST Inv.No',
                'Del Qty', 'Freight Rate per (Rs.)', 'Freight Amt (Rs.)', 'FG/RM', 'REMARKS'
            ]
        
        # Set headers in row 13
        for col, header in enumerate(headers, 1):
            cell = ws.cell(row=13, column=col, value=header)
            # Formatting will be applied in _apply_formatting method
        
        # Add data rows
        for row_idx, billing_row in enumerate(billing_data, 14):
            # Handle split rows - show blank for certain fields
            sl_no_value = billing_row.sl_no if billing_row.sl_no > 0 else ""
            del_qty_value = billing_row.del_qty if not billing_row.is_split_row else ""
            gross_wt_value = billing_row.gross_wt if not billing_row.is_split_row else ""
            weight_value = billing_row.weight if not billing_row.is_split_row else ""
            freight_rate_value = billing_row.freight_rate if not billing_row.is_split_row else ""
            
            # For Saligramam (ADDRESS_3), "Value of Supply" should use freight rate
            # For other addresses, use freight amount
            if include_distributor_code:  # Saligramam/SRICITY
                value_of_supply_value = billing_row.freight_rate if not billing_row.is_split_row else ""
            else:  # Other addresses
                value_of_supply_value = billing_row.freight_amt if not billing_row.is_split_row else ""
            
            col = 1
            ws.cell(row=row_idx, column=col, value=sl_no_value); col += 1  # Sl.No
            ws.cell(row=row_idx, column=col, value=billing_row.invoice_date); col += 1  # Invoice Date
            ws.cell(row=row_idx, column=col, value=billing_row.ship_to_party_name); col += 1  # Ship To Party Name
            ws.cell(row=row_idx, column=col, value=billing_row.city); col += 1  # City
            
            # Conditionally add Distributor Code column
            if include_distributor_code:
                ws.cell(row=row_idx, column=col, value=billing_row.distributor_code); col += 1  # Distributor Code
            
            ws.cell(row=row_idx, column=col, value=billing_row.delivery_no); col += 1  # Delivery No
            ws.cell(row=row_idx, column=col, value=billing_row.invoice_no); col += 1  # Invoice No
            ws.cell(row=row_idx, column=col, value=billing_row.shipment_no); col += 1  # Shipment No
            ws.cell(row=row_idx, column=col, value=billing_row.truck_no); col += 1  # Truck No
            ws.cell(row=row_idx, column=col, value=billing_row.truck_type); col += 1  # Truck Type
            ws.cell(row=row_idx, column=col, value=billing_row.jk_lr_no); col += 1  # JK Lr NO
            ws.cell(row=row_idx, column=col, value=gross_wt_value); col += 1  # Gross WT
            ws.cell(row=row_idx, column=col, value=billing_row.gst_inv_no); col += 1  # GST Inv.No
            ws.cell(row=row_idx, column=col, value=del_qty_value); col += 1  # Del Qty
            ws.cell(row=row_idx, column=col, value=freight_rate_value); col += 1  # Freight Rate per (Rs.)
            ws.cell(row=row_idx, column=col, value=value_of_supply_value); col += 1  # Value of Supply / Freight Amt (Rs.)
            ws.cell(row=row_idx, column=col, value=billing_row.fg_rm); col += 1  # FG/RM
            ws.cell(row=row_idx, column=col, value=billing_row.remarks); col += 1  # REMARKS
    
    def _add_calculations(self, ws, billing_data: List[BillingRow], start_row: int, recipient_address: RecipientAddress):
        """Add calculation summary at the bottom"""
        
        # Calculate totals (only from non-split rows)
        # For Saligramam (ADDRESS_3), use freight_rate; for others, use freight_amt
        include_distributor_code = (recipient_address == RecipientAddress.ADDRESS_3)
        
        if include_distributor_code:  # Saligramam/SRICITY - use freight rate
            total_invoice_value = sum(row.freight_rate for row in billing_data if not row.is_split_row)
        else:  # Other addresses - use freight amount
            total_invoice_value = sum(row.freight_amt for row in billing_data if not row.is_split_row)
            
        igst_12_percent = total_invoice_value * 0.12
        final_total = total_invoice_value + igst_12_percent
        
        # Determine column positions based on whether distributor code is included
        label_col = 15 if include_distributor_code else 14
        value_col = 16 if include_distributor_code else 15
        
        # Add totals
        ws.cell(row=start_row, column=label_col, value="Total Invoice Value")
        ws.cell(row=start_row, column=value_col, value=round(total_invoice_value, 2))
        
        ws.cell(row=start_row + 1, column=label_col, value="IGST 12%")
        ws.cell(row=start_row + 1, column=value_col, value=round(igst_12_percent, 2))
        
        ws.cell(row=start_row + 2, column=label_col, value="Total Invoice Value")
        ws.cell(row=start_row + 2, column=value_col, value=round(final_total, 2))
        
        # Amount in words
        amount_words = self._number_to_words(final_total)
        ws.cell(row=start_row + 3, column=label_col, value="Amount Total")
        ws.cell(row=start_row + 3, column=value_col, value=amount_words)
        
        # Company signature
        ws.cell(row=start_row + 5, column=value_col, value="Quickfly Supply chain Solutions Pvt Ltd.,")
        ws.cell(row=start_row + 8, column=value_col, value="Authorized Signatory")
    
    def _number_to_words(self, amount: float) -> str:
        """Convert number to words in Indian currency format"""
        try:
            # Split into rupees and paisa
            rupees = int(amount)
            paisa = int((amount - rupees) * 100)
            
            # Convert to words
            try:
                rupees_words = num2words(rupees, lang='en_IN').title()
            except:
                # Fallback to regular English if en_IN not available
                rupees_words = num2words(rupees, lang='en').title()
            
            if paisa > 0:
                paisa_words = num2words(paisa, lang='en').title()
                return f"Rupees {rupees_words} and Paisa {paisa_words} Only"
            else:
                return f"Rupees {rupees_words} Only"
                
        except Exception as e:
            logger.error(f"Error converting number to words: {str(e)}")
            return f"Rupees {int(amount)} Only"
    
    def _apply_formatting(self, ws):
        """Apply formatting to the worksheet"""
        
        # Set column widths
        column_widths = {
            'A': 5, 'B': 12, 'C': 20, 'D': 12, 'E': 12, 'F': 12,
            'G': 12, 'H': 12, 'I': 12, 'J': 12, 'K': 10, 'L': 15,
            'M': 8, 'N': 10, 'O': 12, 'P': 12, 'Q': 8, 'R': 12, 'S': 12
        }
        
        for col, width in column_widths.items():
            ws.column_dimensions[col].width = width
        
        # Define colors and styles to match the reference template
        thin_border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )
        
        # Header background colors to match the template
        title_fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")  # White
        company_fill = PatternFill(start_color="B4C6E7", end_color="B4C6E7", fill_type="solid")  # Light blue
        table_header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")  # Blue header
        info_section_fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")  # White
        
        # Apply header formatting to match template
        # Title row - clean with bold text
        ws['A1'].fill = title_fill
        ws['A1'].font = Font(bold=True, size=14, color="000000")
        
        # Company name and details - light blue background like template
        for row in range(2, 5):
            for col in range(1, 20):
                cell = ws.cell(row=row, column=col)
                cell.fill = company_fill
                if row == 2:  # Company name
                    cell.font = Font(bold=True, size=12, color="000000")
        
        # Information section (rows 6-11) - white background with borders and bold labels
        for row in range(6, 12):
            for col in range(1, 20):
                cell = ws.cell(row=row, column=col)
                cell.fill = info_section_fill
                cell.border = thin_border
                # Make labels bold and blue
                if col in [1, 16]:  # Label columns
                    cell.font = Font(bold=True, size=10, color="4472C4")
        
        # Table headers (row 13) - Blue background with white text and bold to match template
        max_col = 18  # Default for non-distributor code (removed weight column)
        if ws.cell(row=13, column=5).value == "Distributor Code":
            max_col = 19  # Extended for distributor code column
            
        for col in range(1, max_col):
            header_cell = ws.cell(row=13, column=col)
            header_cell.fill = table_header_fill
            header_cell.font = Font(bold=True, size=10, color="FFFFFF")
            header_cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
            header_cell.border = thin_border
        
        # Data rows - alternating colors
        data_start_row = 14
        last_data_row = data_start_row
        
        # Find last data row
        for row in range(data_start_row, ws.max_row + 1):
            if ws.cell(row=row, column=1).value is not None or ws.cell(row=row, column=2).value is not None:
                last_data_row = row
            else:
                break
        
        # Data rows - clean white background with borders like the template
        light_row_fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")  # White
        alt_row_fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")  # White (no alternating in template)
        
        for row in range(data_start_row, last_data_row + 1):
            row_fill = light_row_fill  # All rows white like template
            for col in range(1, max_col):
                cell = ws.cell(row=row, column=col)
                cell.fill = row_fill
                cell.border = thin_border
                cell.alignment = Alignment(horizontal='center', vertical='center')
                
                # Right align numeric columns (updated for removed weight column)
                if col in [1, 12, 14, 15, 16]:  # Numeric columns: Sl.No, Gross WT, Del Qty, Freight Rate, Value of Supply/Freight Amt
                    cell.alignment = Alignment(horizontal='right', vertical='center')
        
        # Summary section formatting - clean white with borders
        summary_start_row = last_data_row + 2
        summary_fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")  # White
        
        for row in range(summary_start_row, summary_start_row + 6):
            for col in range(max_col - 3, max_col):
                cell = ws.cell(row=row, column=col)
                if cell.value:
                    cell.fill = summary_fill
                    cell.border = thin_border
                    if "Total" in str(cell.value) or "IGST" in str(cell.value):
                        cell.font = Font(bold=True)
        
        # Set row heights for better appearance
        for row in range(1, ws.max_row + 1):
            ws.row_dimensions[row].height = 20
        
        # Special formatting for header rows
        ws.row_dimensions[1].height = 25  # Title
        ws.row_dimensions[13].height = 30  # Table headers
