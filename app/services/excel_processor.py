import pandas as pd
from datetime import datetime
from typing import List, Dict, Any, Tuple
import logging
from app.models import MasterDataRow

logger = logging.getLogger(__name__)

class ExcelProcessor:
    def __init__(self):
        pass
    
    async def read_master_data(self, file_path: str) -> pd.DataFrame:
        """Read master data from Excel file"""
        try:
            # Try to read the Excel file
            df = pd.read_excel(file_path)
            
            # Standardize column names
            df = self.standardize_column_names(df)
            
            logger.info(f"Successfully read {len(df)} rows from master data")
            logger.info(f"Columns after standardization: {list(df.columns)}")
            return df
        except Exception as e:
            logger.error(f"Error reading master data: {str(e)}")
            raise Exception(f"Failed to read master data: {str(e)}")
    
    def filter_data_by_criteria(self, df: pd.DataFrame, from_date: str, to_date: str, city: str, client_invoice_date: str) -> pd.DataFrame:
        """Filter master data based on date range, city, and exact client invoice date match"""
        try:
            # Try multiple date formats for input dates
            date_formats = ["%d/%m/%Y", "%d.%m.%Y", "%d-%m-%Y"]
            from_dt = None
            to_dt = None
            
            for fmt in date_formats:
                try:
                    from_dt = datetime.strptime(from_date, fmt)
                    to_dt = datetime.strptime(to_date, fmt)
                    break
                except ValueError:
                    continue
            
            if from_dt is None or to_dt is None:
                raise ValueError(f"Could not parse dates. Supported formats: {date_formats}")
            
            # Convert InvoiceDate column to datetime with multiple format support
            df['InvoiceDate_dt'] = None
            for fmt in date_formats:
                mask = df['InvoiceDate_dt'].isna()
                if mask.any():
                    df.loc[mask, 'InvoiceDate_dt'] = pd.to_datetime(
                        df.loc[mask, 'InvoiceDate'], format=fmt, errors='coerce'
                    )
            
            # Remove rows where date parsing failed
            valid_dates = df['InvoiceDate_dt'].notna()
            if not valid_dates.any():
                raise ValueError("No valid dates found in InvoiceDate column")
            
            df_valid = df[valid_dates].copy()
            
            # Filter by date range (inclusive)
            date_filtered = df_valid[
                (df_valid['InvoiceDate_dt'] >= from_dt) & 
                (df_valid['InvoiceDate_dt'] <= to_dt)
            ]
            
            logger.info(f"Date filtering: {len(df_valid)} -> {len(date_filtered)} rows")
            
            # Now filter by city using ToLocation/City field
            city_filtered = self._filter_by_city(date_filtered, city)
            
            logger.info(f"City filtering: {len(date_filtered)} -> {len(city_filtered)} rows")
            
            # Filter by exact client invoice date match
            client_date_filtered = self._filter_by_client_invoice_date(city_filtered, client_invoice_date)
            
            logger.info(f"Final result: {len(client_date_filtered)} rows after date, city, and client invoice date filtering")
            return client_date_filtered.drop('InvoiceDate_dt', axis=1)
            
        except Exception as e:
            logger.error(f"Error filtering data: {str(e)}")
            raise Exception(f"Failed to filter data: {str(e)}")
    
    def _filter_by_city(self, df: pd.DataFrame, target_city: str) -> pd.DataFrame:
        """Filter data based on standardized city names from ToLocation field"""
        try:
            # Get unique values from ToLocation/City field to analyze
            location_col = 'City'  # Default from standardization
            if location_col not in df.columns and 'ToLocation' in df.columns:
                location_col = 'ToLocation'
            elif location_col not in df.columns:
                logger.warning("No ToLocation or City column found, skipping city filtering")
                return df
            
            # Debug: Print unique city values
            unique_cities = df[location_col].unique()
            logger.info(f"Unique city values in data: {unique_cities[:10]}")  # Show first 10
            
            # Standardize city names in the data
            df_copy = df.copy()
            df_copy['StandardizedCity'] = df_copy[location_col].apply(self._standardize_city_name)
            
            # Debug: Print standardized values
            unique_std_cities = df_copy['StandardizedCity'].unique()
            logger.info(f"Unique standardized cities: {unique_std_cities[:10]}")
            
            # Standardize target city
            target_city_std = self._standardize_city_name(target_city)
            logger.info(f"Target city standardized: '{target_city}' -> '{target_city_std}'")
            
            # Filter by standardized city
            city_filtered = df_copy[df_copy['StandardizedCity'].str.contains(target_city_std, case=False, na=False)]
            
            # Remove the temporary column
            city_filtered = city_filtered.drop('StandardizedCity', axis=1)
            
            logger.info(f"City filtering: {len(df)} -> {len(city_filtered)} rows for city '{target_city}'")
            return city_filtered
            
        except Exception as e:
            logger.error(f"Error filtering by city: {str(e)}")
            return df  # Return original df if city filtering fails
    
    def _standardize_city_name(self, city_value: str) -> str:
        """Standardize city names by removing VB- prefix and cleaning up"""
        if pd.isna(city_value):
            return ""
        
        city_str = str(city_value).strip()
        
        # Remove VB- prefix if present
        if city_str.upper().startswith('VB-'):
            city_str = city_str[3:].strip()
        
        # Additional cleanup
        city_str = city_str.replace('_', ' ').strip()
        
        # Map common variations to standard names
        city_mapping = {
            'NELIMANGALA': 'Nelimangala',
            'NELAMANGALA': 'Nelimangala', 
            'BANGALORE': 'Nelimangala',  # If Bangalore data should map to Nelimangala
            'BENGALURU': 'Nelimangala',
            'PALLADAM': 'Palladam',
            'SALIGRAMAM': 'Saligramam',
            'SALEM': 'Saligramam',  # If Salem maps to Saligramam
        }
        
        city_upper = city_str.upper()
        for key, value in city_mapping.items():
            if key in city_upper:
                return value
        
        return city_str
    
    def _filter_by_client_invoice_date(self, df: pd.DataFrame, target_client_invoice_date: str) -> pd.DataFrame:
        """Filter data based on exact match of ClientInvoiceDate"""
        try:
            # Check if ClientInvoiceDate column exists
            if 'ClientInvoiceDate' not in df.columns:
                logger.warning("ClientInvoiceDate column not found, skipping client invoice date filtering")
                return df
            
            # Debug: Show sample ClientInvoiceDate values
            sample_values = df['ClientInvoiceDate'].dropna().head(5).tolist()
            logger.info(f"Sample ClientInvoiceDate values: {sample_values}")
            logger.info(f"Target client invoice date to match: '{target_client_invoice_date}'")
            
            # Parse target date with multiple format support
            date_formats = ["%d/%m/%Y", "%d.%m.%Y", "%d-%m-%Y"]
            target_dt = None
            
            for fmt in date_formats:
                try:
                    target_dt = datetime.strptime(target_client_invoice_date, fmt)
                    break
                except ValueError:
                    continue
            
            if target_dt is None:
                raise ValueError(f"Could not parse client invoice date: {target_client_invoice_date}")
            
            # Convert ClientInvoiceDate column to datetime using a more robust approach
            df_copy = df.copy()
            
            # Initialize with NaT (Not a Time)
            df_copy['ClientInvoiceDate_dt'] = pd.NaT
            
            # Try multiple formats for the data - "May 02 2025" format first since that's what we have
            data_formats = ["%b %d %Y", "%B %d %Y", "%d/%m/%Y", "%d.%m.%Y", "%d-%m-%Y"]
            
            for fmt in data_formats:
                # Only try to parse rows where we haven't successfully parsed yet
                mask = df_copy['ClientInvoiceDate_dt'].isna()
                if mask.any():
                    try:
                        df_copy.loc[mask, 'ClientInvoiceDate_dt'] = pd.to_datetime(
                            df_copy.loc[mask, 'ClientInvoiceDate'], format=fmt, errors='coerce'
                        )
                        logger.info(f"Successfully parsed {(~df_copy.loc[mask, 'ClientInvoiceDate_dt'].isna()).sum()} dates with format {fmt}")
                    except Exception as e:
                        logger.debug(f"Format {fmt} failed: {e}")
                        continue
            
            # Remove rows where date parsing failed
            valid_dates = df_copy['ClientInvoiceDate_dt'].notna()
            if not valid_dates.any():
                logger.warning("No valid ClientInvoiceDate values found")
                return pd.DataFrame()  # Return empty dataframe
            
            df_valid = df_copy[valid_dates].copy()
            logger.info(f"Successfully parsed {len(df_valid)} out of {len(df)} rows for ClientInvoiceDate")
            
            # Ensure the datetime column is clean - convert to datetime again to ensure proper type
            df_valid['ClientInvoiceDate_dt'] = pd.to_datetime(df_valid['ClientInvoiceDate_dt'])
            
            # Double-check that we have a proper datetime column
            if not pd.api.types.is_datetime64_any_dtype(df_valid['ClientInvoiceDate_dt']):
                logger.error("ClientInvoiceDate_dt column is not a datetime type after conversion")
                return pd.DataFrame()
            
            # Log some sample converted values for debugging
            sample_dates = df_valid['ClientInvoiceDate_dt'].dropna().head(3).tolist()
            logger.info(f"Sample converted ClientInvoiceDate values: {sample_dates}")
            logger.info(f"Target date to match: {target_dt}")
            logger.info(f"DateTime column dtype: {df_valid['ClientInvoiceDate_dt'].dtype}")
            
            # Filter by exact date match using a safer approach
            target_date = target_dt.date()
            
            # Ensure all datetime values are valid before using .dt accessor
            clean_datetime_mask = df_valid['ClientInvoiceDate_dt'].notna()
            df_clean = df_valid[clean_datetime_mask].copy()
            
            if len(df_clean) == 0:
                logger.warning("No clean datetime values found after validation")
                return pd.DataFrame()
            
            logger.info(f"Using {len(df_clean)} rows with clean datetime values for filtering")
            
            # Create boolean mask by comparing dates safely
            try:
                # Use vectorized operation with proper error handling
                date_filtered = df_clean[df_clean['ClientInvoiceDate_dt'].dt.date == target_date].copy()
                logger.info(f"Vectorized date comparison successful")
            except Exception as e:
                logger.warning(f"Vectorized date comparison failed: {e}. Using row-by-row comparison.")
                # Fallback to row-by-row comparison
                mask = []
                for idx, row in df_clean.iterrows():
                    try:
                        if pd.notna(row['ClientInvoiceDate_dt']):
                            row_date = row['ClientInvoiceDate_dt'].date()
                            mask.append(row_date == target_date)
                        else:
                            mask.append(False)
                    except Exception:
                        mask.append(False)
                
                date_filtered = df_clean[mask].copy()
            
            # Remove the temporary column
            if 'ClientInvoiceDate_dt' in date_filtered.columns:
                date_filtered = date_filtered.drop('ClientInvoiceDate_dt', axis=1)
            
            logger.info(f"Client invoice date filtering: {len(df)} -> {len(date_filtered)} rows for date '{target_client_invoice_date}'")
            return date_filtered
            
        except Exception as e:
            logger.error(f"Error filtering by client invoice date: {str(e)}")
            raise Exception(f"Failed to filter by client invoice date: {str(e)}")
    
    def handle_split_values(self, df: pd.DataFrame) -> pd.DataFrame:
        """Handle LoadId and TripID values that contain '/' separators"""
        try:
            expanded_rows = []
            
            for _, row in df.iterrows():
                # Check for splits using just '/' separator
                load_id_str = str(row['LoadId']).strip()
                trip_id_str = str(row['TripID']).strip()
                
                # Split on '/' and clean up whitespace
                load_ids = [id.strip() for id in load_id_str.split('/') if id.strip()]
                trip_ids = [id.strip() for id in trip_id_str.split('/') if id.strip()]
                
                # If no splits found, keep original row
                if len(load_ids) <= 1 and len(trip_ids) <= 1:
                    expanded_rows.append(row)
                    continue
                
                # Handle mismatched counts - use max splits
                max_splits = max(len(load_ids), len(trip_ids))
                
                # Pad shorter list with last value
                while len(load_ids) < max_splits:
                    load_ids.append(load_ids[-1])
                while len(trip_ids) < max_splits:
                    trip_ids.append(trip_ids[-1])
                
                # Create new rows for each split
                for i, (load_id, trip_id) in enumerate(zip(load_ids, trip_ids)):
                    new_row = row.copy()
                    new_row['LoadId'] = load_id
                    new_row['TripID'] = trip_id
                    
                    # Del Qty handling: First row gets original quantity, others get 0
                    if i > 0:
                        new_row['TotalQty'] = 0
                    
                    # Increment GST Invoice Number for subsequent rows
                    if i > 0 and 'InvoiceNumber' in new_row:
                        invoice_num = str(new_row['InvoiceNumber']).strip()
                        if invoice_num:
                            # Extract the numeric part from the end
                            import re
                            match = re.search(r'(\d+)$', invoice_num)
                            if match:
                                # Get the numeric suffix
                                num_part = match.group(1)
                                prefix = invoice_num[:-len(num_part)]
                                
                                # Increment the number
                                new_num = int(num_part) + i
                                # Preserve leading zeros
                                new_num_str = str(new_num).zfill(len(num_part))
                                new_invoice_num = prefix + new_num_str
                                new_row['InvoiceNumber'] = new_invoice_num
                    
                    expanded_rows.append(new_row)
            
            result_df = pd.DataFrame(expanded_rows)
            split_count = len(result_df) - len(df)
            logger.info(f"Expanded {len(df)} rows to {len(result_df)} rows ({split_count} additional rows from splits)")
            return result_df
            
        except Exception as e:
            logger.error(f"Error handling split values: {str(e)}")
            raise Exception(f"Failed to handle split values: {str(e)}")
    
    def extract_freight_bill_number(self, df: pd.DataFrame, client_invoice_date: str) -> str:
        """Extract freight bill number based on exact client invoice date match from ClientInvoiceNo and ClientInvoiceDate"""
        try:
            # Parse the target client invoice date
            date_formats = ["%d/%m/%Y", "%d.%m.%Y", "%d-%m-%Y"]
            target_dt = None
            
            for fmt in date_formats:
                try:
                    target_dt = datetime.strptime(client_invoice_date, fmt)
                    break
                except ValueError:
                    continue
            
            if target_dt is None:
                logger.warning(f"Could not parse client invoice date: {client_invoice_date}")
                return "N/A"
            
            # Check if ClientInvoiceDate column exists
            if 'ClientInvoiceDate' not in df.columns or 'ClientInvoiceNo' not in df.columns:
                logger.warning("ClientInvoiceDate or ClientInvoiceNo column not found")
                return "N/A"
            
            # Create a copy and filter out null values first
            df_copy = df[df['ClientInvoiceDate'].notna() & df['ClientInvoiceNo'].notna()].copy()
            
            if df_copy.empty:
                logger.warning("No valid ClientInvoiceDate/ClientInvoiceNo data found")
                return "N/A"
            
            # Convert ClientInvoiceDate to datetime with multiple format support
            df_copy['ClientInvoiceDate_dt'] = None
            
            # Try multiple formats for the data (similar to _filter_by_client_invoice_date method)
            for fmt in ["%b %d %Y", "%d/%m/%Y", "%d.%m.%Y", "%d-%m-%Y"]:
                mask = df_copy['ClientInvoiceDate_dt'].isna()
                if mask.any():
                    df_copy.loc[mask, 'ClientInvoiceDate_dt'] = pd.to_datetime(
                        df_copy.loc[mask, 'ClientInvoiceDate'], format=fmt, errors='coerce'
                    )
            
            # Remove rows where date parsing failed
            df_valid = df_copy[df_copy['ClientInvoiceDate_dt'].notna()].copy()
            
            if df_valid.empty:
                logger.warning("No valid parsed dates found")
                return "N/A"
            
            # Find records with exact date match
            target_date = target_dt.date()
            
            # Use safe date comparison
            try:
                # Try vectorized comparison first
                date_matches = df_valid[df_valid['ClientInvoiceDate_dt'].dt.date == target_date]
            except Exception as e:
                logger.warning(f"Vectorized date comparison failed: {e}. Using row-by-row comparison.")
                # Fallback to row-by-row comparison
                mask = []
                for idx, row in df_valid.iterrows():
                    try:
                        if pd.notna(row['ClientInvoiceDate_dt']):
                            row_date = row['ClientInvoiceDate_dt'].date()
                            mask.append(row_date == target_date)
                        else:
                            mask.append(False)
                    except Exception:
                        mask.append(False)
                
                date_matches = df_valid[mask].copy()
            
            if not date_matches.empty:
                # Return the first ClientInvoiceNo found for that exact date
                freight_bill_no = date_matches.iloc[0]['ClientInvoiceNo']
                logger.info(f"Found freight bill number: {freight_bill_no} for client invoice date: {client_invoice_date}")
                return str(freight_bill_no)
            else:
                logger.warning(f"No freight bill number found for client invoice date: {client_invoice_date}")
                return "N/A"
                
        except Exception as e:
            logger.error(f"Error extracting freight bill number: {str(e)}")
            return "N/A"
    
    def validate_data_structure(self, df: pd.DataFrame) -> bool:
        """Validate that the master data has required columns"""
        required_columns = [
            'LoadId', 'TripID', 'VehicleNumber', 'LrNumber', 'InvoiceNumber',
            'ClientTruckType', 'TotalQty', 'Weight', 'InvoiceDate', 'City'
        ]
        
        # Get actual columns (case-insensitive check)
        actual_columns = list(df.columns)
        actual_columns_lower = [col.lower() for col in actual_columns]
        required_columns_lower = [col.lower() for col in required_columns]
        
        missing_columns = []
        for required_col in required_columns:
            if required_col.lower() not in actual_columns_lower:
                missing_columns.append(required_col)
        
        if missing_columns:
            logger.error(f"Missing required columns: {missing_columns}")
            logger.info(f"Available columns: {actual_columns}")
            
            # Provide helpful suggestions
            suggestions = []
            if 'City' in missing_columns:
                city_alternatives = ['ToLocation', 'FromLocation', 'Destination', 'Location']
                available_alternatives = [col for col in actual_columns if any(alt.lower() in col.lower() for alt in city_alternatives)]
                if available_alternatives:
                    suggestions.append(f"For 'City', found alternatives: {available_alternatives}")
            
            suggestion_text = " Suggestions: " + "; ".join(suggestions) if suggestions else ""
            raise Exception(f"Master data is missing required columns: {missing_columns}.{suggestion_text}")
        
        return True
    
    def standardize_column_names(self, df: pd.DataFrame) -> pd.DataFrame:
        """Standardize column names to match expected format"""
        # Column mapping for common variations
        column_mapping = {
            'loadid': 'LoadId',
            'load_id': 'LoadId',
            'tripid': 'TripID', 
            'trip_id': 'TripID',
            'vehiclenumber': 'VehicleNumber',
            'vehicle_number': 'VehicleNumber',
            'lrnumber': 'LrNumber',
            'lr_number': 'LrNumber',
            'invoicenumber': 'InvoiceNumber',
            'invoice_number': 'InvoiceNumber',
            'clienttrucktype': 'ClientTruckType',
            'client_truck_type': 'ClientTruckType',
            'totalqty': 'TotalQty',
            'total_qty': 'TotalQty',
            'invoicedate': 'InvoiceDate',
            'invoice_date': 'InvoiceDate',
            'city': 'City',
            'tolocation': 'City',  # Map ToLocation to City
            'to_location': 'City',
            'fromlocation': 'FromLocation',
            'from_location': 'FromLocation',
            'clientinvoiceno': 'ClientInvoiceNo',
            'client_invoice_no': 'ClientInvoiceNo',
            'clientinvoicedate': 'ClientInvoiceDate',
            'client_invoice_date': 'ClientInvoiceDate'
        }
        
        # Create new column names
        new_columns = []
        for col in df.columns:
            col_lower = str(col).lower().strip()
            if col_lower in column_mapping:
                new_columns.append(column_mapping[col_lower])
            else:
                new_columns.append(col)
        
        # Rename columns
        df.columns = new_columns
        
        # Special handling for City column - if we don't have City but have ToLocation, copy it
        if 'City' not in df.columns and 'ToLocation' in df.columns:
            df['City'] = df['ToLocation']
            logger.info("Mapped ToLocation to City column")
        
        return df
