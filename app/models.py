from pydantic import BaseModel
from datetime import date
from typing import Optional, List
from enum import Enum

class RecipientAddress(str, Enum):
    ADDRESS_1 = "Village Teppada Begur 34th Km Stone ,National Highway-4,Bangalore Karnataka-562123,India"
    ADDRESS_2 = "No : 383/2B , Near MVS Nagar Panikkampatti ,Palladam,Pin : 641664 Dist : Coimbatore"
    ADDRESS_3 = "VARUN BEVERAGES LIMITED - SRICITY\n3010,PEEPULBOULEVARD,SECTOR-40,\nSRICITY,SATYAVEDU MANDAL,CHITTOOR,\nANDHRAPRADESH - 517646"

class BillingRequest(BaseModel):
    from_date: str  # DD/MM/YYYY format
    to_date: str    # DD/MM/YYYY format
    recipient_address: RecipientAddress
    delivery_month: str
    freight_rate: float
    client_invoice_date: str  # DD/MM/YYYY format - exact match filter

class MasterDataRow(BaseModel):
    LoadId: str
    TripID: str
    VehicleNumber: str
    LrNumber: str
    InvoiceNumber: str
    ClientTruckType: str
    TotalQty: int
    Weight: float
    InvoiceDate: str
    City: str
    ClientInvoiceNo: Optional[str] = None
    ClientInvoiceDate: Optional[str] = None

class BillingRow(BaseModel):
    sl_no: int
    invoice_date: str
    ship_to_party_name: str = "VARUN BEVERAGES"
    city: str
    distributor_code: str = ""  # For SRICITY address only
    delivery_no: str
    invoice_no: str
    shipment_no: str = ""
    truck_no: str
    jk_lr_no: str
    gst_inv_no: str
    truck_type: str
    del_qty: int
    gross_wt: float
    weight: float
    freight_rate: float
    freight_amt: float
    fg_rm: str = "FG"
    remarks: str = ""
    is_split_row: bool = False  # Flag to identify split rows

class BillingResponse(BaseModel):
    success: bool
    message: str
    filename: Optional[str] = None
    total_rows: Optional[int] = None
    total_amount: Optional[float] = None
