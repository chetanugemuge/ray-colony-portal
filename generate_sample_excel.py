#!/usr/bin/env python3
"""
Ray Colony Portal - Sample Data Generator
Generates dummy Excel file with Ray Colony data for testing
"""

import pandas as pd
from datetime import datetime, timedelta

def generate_sample_data():
    """Generate comprehensive sample data for Ray Colony"""
    
    # 1. MEMBERS DATA
    members_data = [
        {"Member ID": 1, "Name": "Raj Kumar", "Age": 35, "Building Number": "A", "Flat Number": 101, "Phone": "9876543210", "Email": "raj.kumar@email.com"},
        {"Member ID": 2, "Name": "Priya Singh", "Age": 28, "Building Number": "A", "Flat Number": 102, "Phone": "9876543211", "Email": "priya.singh@email.com"},
        {"Member ID": 3, "Name": "Amit Patel", "Age": 42, "Building Number": "B", "Flat Number": 201, "Phone": "9876543212", "Email": "amit.patel@email.com"},
        {"Member ID": 4, "Name": "Neha Verma", "Age": 32, "Building Number": "B", "Flat Number": 202, "Phone": "9876543213", "Email": "neha.verma@email.com"},
        {"Member ID": 5, "Name": "Vikram Sharma", "Age": 45, "Building Number": "A", "Flat Number": 103, "Phone": "9876543214", "Email": "vikram.sharma@email.com"},
        {"Member ID": 6, "Name": "Anjali Gupta", "Age": 30, "Building Number": "C", "Flat Number": 301, "Phone": "9876543215", "Email": "anjali.gupta@email.com"},
        {"Member ID": 7, "Name": "Suresh Rao", "Age": 55, "Building Number": "C", "Flat Number": 302, "Phone": "9876543216", "Email": "suresh.rao@email.com"},
        {"Member ID": 8, "Name": "Divya Nair", "Age": 26, "Building Number": "A", "Flat Number": 104, "Phone": "9876543217", "Email": "divya.nair@email.com"},
        {"Member ID": 9, "Name": "Arjun Reddy", "Age": 38, "Building Number": "B", "Flat Number": 203, "Phone": "9876543218", "Email": "arjun.reddy@email.com"},
        {"Member ID": 10, "Name": "Meera Joshi", "Age": 29, "Building Number": "C", "Flat Number": 303, "Phone": "9876543219", "Email": "meera.joshi@email.com"},
    ]

    # 2. VEHICLES DATA
    vehicles_data = [
        {"Vehicle ID": "V1", "Member ID": 1, "Vehicle Type": "Car", "Vehicle Number": "MH04AB1234", "Brand": "Maruti", "Model": "Swift", "Year": 2020},
        {"Vehicle ID": "V2", "Member ID": 2, "Vehicle Type": "Bike", "Vehicle Number": "MH04AB1235", "Brand": "Honda", "Model": "Activa", "Year": 2019},
        {"Vehicle ID": "V3", "Member ID": 3, "Vehicle Type": "Car", "Vehicle Number": "MH04AB1236", "Brand": "Hyundai", "Model": "i20", "Year": 2021},
        {"Vehicle ID": "V4", "Member ID": 4, "Vehicle Type": "Car", "Vehicle Number": "MH04AB1237", "Brand": "Tata", "Model": "Nexon", "Year": 2018},
        {"Vehicle ID": "V5", "Member ID": 5, "Vehicle Type": "Car", "Vehicle Number": "MH04AB1238", "Brand": "Toyota", "Model": "Fortuner", "Year": 2019},
        {"Vehicle ID": "V6", "Member ID": 6, "Vehicle Type": "Bike", "Vehicle Number": "MH04AB1239", "Brand": "Bajaj", "Model": "Pulsar", "Year": 2022},
        {"Vehicle ID": "V7", "Member ID": 7, "Vehicle Type": "Car", "Vehicle Number": "MH04AB1240", "Brand": "Mahindra", "Model": "XUV500", "Year": 2017},
        {"Vehicle ID": "V8", "Member ID": 8, "Vehicle Type": "Scooter", "Vehicle Number": "MH04AB1241", "Brand": "TVS", "Model": "Jupiter", "Year": 2020},
        {"Vehicle ID": "V9", "Member ID": 9, "Vehicle Type": "Bike", "Vehicle Number": "MH04AB1242", "Brand": "Royal Enfield", "Model": "Bullet", "Year": 2021},
        {"Vehicle ID": "V10", "Member ID": 10, "Vehicle Type": "Car", "Vehicle Number": "MH04AB1243", "Brand": "Kia", "Model": "Seltos", "Year": 2022},
    ]

    # 3. SERVICES DATA (TV/WiFi/Recharge)
    services_data = [
        {"Service ID": "S1", "Member ID": 1, "Service Type": "TV", "Provider": "Dish TV", "Monthly Cost": 300, "Renewal Date": "2026-07-15"},
        {"Service ID": "S2", "Member ID": 2, "Service Type": "WiFi", "Provider": "Airtel", "Monthly Cost": 799, "Renewal Date": "2026-08-10"},
        {"Service ID": "S3", "Member ID": 3, "Service Type": "TV", "Provider": "DTH", "Monthly Cost": 250, "Renewal Date": "2026-06-20"},
        {"Service ID": "S4", "Member ID": 4, "Service Type": "WiFi", "Provider": "Jio", "Monthly Cost": 499, "Renewal Date": "2026-07-05"},
        {"Service ID": "S5", "Member ID": 5, "Service Type": "TV", "Provider": "Tata Sky", "Monthly Cost": 350, "Renewal Date": "2026-08-30"},
        {"Service ID": "S6", "Member ID": 6, "Service Type": "WiFi", "Provider": "Airtel", "Monthly Cost": 799, "Renewal Date": "2026-07-22"},
        {"Service ID": "S7", "Member ID": 7, "Service Type": "TV", "Provider": "Dish TV", "Monthly Cost": 300, "Renewal Date": "2026-06-15"},
        {"Service ID": "S8", "Member ID": 8, "Service Type": "WiFi", "Provider": "Jio", "Monthly Cost": 499, "Renewal Date": "2026-07-18"},
        {"Service ID": "S9", "Member ID": 9, "Service Type": "TV", "Provider": "DTH", "Monthly Cost": 280, "Renewal Date": "2026-08-12"},
        {"Service ID": "S10", "Member ID": 10, "Service Type": "WiFi", "Provider": "Airtel", "Monthly Cost": 999, "Renewal Date": "2026-06-25"},
    ]

    # 4. SECURITY GUARDS DATA
    guards_data = [
        {"Guard ID": "G1", "Name": "Mohan Kumar", "Shift": "Morning", "Phone": "8765432101", "Experience": 5, "Status": "Active"},
        {"Guard ID": "G2", "Name": "Rajesh Singh", "Shift": "Evening", "Phone": "8765432102", "Experience": 8, "Status": "Active"},
        {"Guard ID": "G3", "Name": "Ashok Verma", "Shift": "Night", "Phone": "8765432103", "Experience": 6, "Status": "Active"},
        {"Guard ID": "G4", "Name": "Ramesh Patel", "Shift": "Morning", "Phone": "8765432104", "Experience": 3, "Status": "Active"},
        {"Guard ID": "G5", "Name": "Sunil Sharma", "Shift": "Evening", "Phone": "8765432105", "Experience": 7, "Status": "Active"},
    ]

    # 5. AMENITIES DATA
    amenities_data = [
        {"Amenity ID": "A1", "Member ID": 1, "Amenity Type": "TV", "Quantity": 1, "Purchase Date": "2020-01-15", "Condition": "Good"},
        {"Amenity ID": "A2", "Member ID": 1, "Amenity Type": "Sofa", "Quantity": 2, "Purchase Date": "2021-06-20", "Condition": "Good"},
        {"Amenity ID": "A3", "Member ID": 2, "Amenity Type": "Furniture", "Quantity": 4, "Purchase Date": "2022-03-10", "Condition": "Fair"},
        {"Amenity ID": "A4", "Member ID": 3, "Amenity Type": "Dining Table", "Quantity": 1, "Purchase Date": "2019-08-22", "Condition": "Good"},
        {"Amenity ID": "A5", "Member ID": 3, "Amenity Type": "AUA Guard", "Quantity": 1, "Purchase Date": "2023-01-05", "Condition": "Good"},
        {"Amenity ID": "A6", "Member ID": 4, "Amenity Type": "TV", "Quantity": 1, "Purchase Date": "2021-11-30", "Condition": "Good"},
        {"Amenity ID": "A7", "Member ID": 5, "Amenity Type": "Furniture", "Quantity": 6, "Purchase Date": "2020-05-14", "Condition": "Fair"},
        {"Amenity ID": "A8", "Member ID": 6, "Amenity Type": "Sofa", "Quantity": 1, "Purchase Date": "2022-09-11", "Condition": "Good"},
        {"Amenity ID": "A9", "Member ID": 7, "Amenity Type": "Dining Table", "Quantity": 1, "Purchase Date": "2018-12-03", "Condition": "Poor"},
        {"Amenity ID": "A10", "Member ID": 8, "Amenity Type": "TV", "Quantity": 1, "Purchase Date": "2023-04-20", "Condition": "Good"},
        {"Amenity ID": "A11", "Member ID": 9, "Amenity Type": "AUA Guard", "Quantity": 1, "Purchase Date": "2022-07-15", "Condition": "Good"},
        {"Amenity ID": "A12", "Member ID": 10, "Amenity Type": "Furniture", "Quantity": 3, "Purchase Date": "2023-02-28", "Condition": "Good"},
    ]

    return members_data, vehicles_data, services_data, guards_data, amenities_data

def create_excel_file():
    """Create Excel file with all sample data"""
    
    try:
        # Import required libraries
        from openpyxl import Workbook
        from openpyxl.styles import Font, PatternFill, Alignment
    except ImportError:
        print("❌ Error: openpyxl not installed")
        print("Install it with: pip install openpyxl pandas")
        return False
    
    # Generate data
    members, vehicles, services, guards, amenities = generate_sample_data()
    
    # Create Excel file with multiple sheets
    try:
        with pd.ExcelWriter('ray-colony-sample.xlsx', engine='openpyxl') as writer:
            pd.DataFrame(members).to_excel(writer, sheet_name='Members', index=False)
            pd.DataFrame(vehicles).to_excel(writer, sheet_name='Vehicles', index=False)
            pd.DataFrame(services).to_excel(writer, sheet_name='Services', index=False)
            pd.DataFrame(guards).to_excel(writer, sheet_name='Security Guards', index=False)
            pd.DataFrame(amenities).to_excel(writer, sheet_name='Amenities', index=False)
        
        print("\n✅ Ray Colony Sample Excel File Created Successfully!")
        print("\n📊 File Details:")
        print(f"   - File Name: ray-colony-sample.xlsx")
        print(f"   - Members: {len(members)}")
        print(f"   - Vehicles: {len(vehicles)}")
        print(f"   - Services: {len(services)}")
        print(f"   - Security Guards: {len(guards)}")
        print(f"   - Amenities: {len(amenities)}")
        print("\n📍 Location: Current directory (./ray-colony-sample.xlsx)")
        print("\n🚀 Next Steps:")
        print("   1. Start backend: cd backend && npm start")
        print("   2. Start frontend: cd frontend && npm start")
        print("   3. Click 'Upload Excel' and select ray-colony-sample.xlsx")
        print("   4. Explore the dashboard!")
        
        return True
    except Exception as e:
        print(f"❌ Error creating Excel file: {str(e)}")
        return False

if __name__ == "__main__":
    print("\n" + "="*50)
    print("Ray Colony Portal - Sample Data Generator")
    print("="*50 + "\n")
    
    # Check if pandas and openpyxl are installed
    try:
        import pandas as pd
        from openpyxl import Workbook
    except ImportError:
        print("❌ Required libraries not installed!")
        print("\nInstall them with:")
        print("  pip install pandas openpyxl")
        exit(1)
    
    # Create the Excel file
    success = create_excel_file()
    
    if not success:
        print("\n❌ Failed to create sample data file")
        exit(1)
    else:
        print("\n" + "="*50)
        print("✨ Setup Complete! Ready to use the portal.")
        print("="*50 + "\n")
