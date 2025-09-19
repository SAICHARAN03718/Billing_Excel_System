# Excel Billing Automation System

A FastAPI web application that automates Excel billing template population from master data using AI-powered extraction.

## Features

- **Smart Data Extraction**: Upload master data and billing templates
- **Date Range Filtering**: Select from/to dates and city for data extraction
- **Address Management**: Choose from predefined recipient addresses
- **AI Integration**: Uses Gemini LLM for intelligent data processing
- **Excel Automation**: Automatically populates billing templates with accurate field mapping
- **Split Record Handling**: Intelligently handles multiple LoadId/TripId values
- **Financial Calculations**: Automated freight calculations and tax computations

## Project Structure

```
Implementation-V2/
├── app/
│   ├── __init__.py
│   ├── main.py              # FastAPI application
│   ├── models.py            # Data models
│   ├── services/
│   │   ├── __init__.py
│   │   ├── excel_processor.py    # Excel processing logic
│   │   ├── gemini_service.py     # Gemini LLM integration
│   │   └── billing_generator.py  # Billing template generation
│   └── templates/
│       ├── index.html       # Main upload form
│       └── result.html      # Results page
├── uploads/                 # Uploaded files storage
├── outputs/                 # Generated files storage
├── static/                  # Static assets (CSS, JS)
├── requirements.txt
└── README.md
```

## Quick Start

1. **Clone and navigate to the project**:
   ```bash
   cd /Users/lelouch/Desktop/JK-V2/Implementation-V2
   ```

2. **Install dependencies**:
   ```bash
   pip install -r requirements.txt
   ```

3. **Set up environment variables**:
   Create a `.env` file with your Gemini API key:
   ```
   GEMINI_API_KEY=your_gemini_api_key_here
   ```

4. **Run the application**:
   ```bash
   uvicorn app.main:app --reload --host 0.0.0.0 --port 8001
   ```

5. **Access the application**:
   Open your browser and go to `http://localhost:8001`

## Current Status
✅ **Application is running successfully!**
- FastAPI server is active on `http://localhost:8001`
- Upload form is accessible and functional
- All dependencies are installed
- File processing logic is implemented
- Excel generation is working
- Gemini AI integration is ready

## Usage

1. **Upload Files**: Upload your master data Excel file and billing template
2. **Select Criteria**: Choose date range, city, recipient address, and freight rate
3. **Generate Bill**: Click submit to generate the populated billing template
4. **Download**: Download the generated Excel file

## API Endpoints

- `GET /`: Main upload form
- `POST /upload`: Process files and generate billing template
- `GET /download/{filename}`: Download generated files

## Configuration

The application includes predefined recipient addresses that can be customized in the code:

- Address 1: Village Teppada Begur, Bangalore
- Address 2: Panikkampatti, Coimbatore  
- Address 3: Varun Beverages Limited - SRICITY

## Data Mapping

The system maps master data fields to billing template fields:

- LoadId → Delivery No
- TripID → Invoice No  
- VehicleNumber → Truck No
- LrNumber → JK Lr No
- InvoiceNumber → GST INV.No
- ClientTruckType → Truck Type
- Total Qty → Del Qty
- Weight → Gross Wt. (and Weight × 1000)

## Features

- **Smart Split Handling**: Automatically handles LoadId/TripId values with "/" separators
- **Financial Calculations**: Automated freight amount and tax calculations
- **Number to Words**: Converts amounts to written format
- **Date Validation**: DD/MM/YYYY format validation
- **Error Handling**: Comprehensive error handling and user feedback

## License

This project is for internal use.
