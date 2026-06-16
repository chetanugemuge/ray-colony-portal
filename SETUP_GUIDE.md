# Ray Colony Portal - Complete Setup & Installation Guide

## 📋 Table of Contents
1. [Prerequisites](#prerequisites)
2. [Installation](#installation)
3. [Running the Application](#running-the-application)
4. [Generating Sample Data](#generating-sample-data)
5. [Usage Guide](#usage-guide)
6. [API Documentation](#api-documentation)
7. [Troubleshooting](#troubleshooting)
8. [Deployment](#deployment)

---

## Prerequisites

Before you begin, ensure you have installed:

### Required Software
- **Node.js** (v14 or higher) - [Download](https://nodejs.org/)
- **npm** (comes with Node.js)
- **Git** - [Download](https://git-scm.com/)
- **Python 3.6+** (optional, for generating sample Excel) - [Download](https://www.python.org/)

### Verify Installation
```bash
node --version
npm --version
git --version
python --version
```

---

## Installation

### Step 1: Clone the Repository

```bash
git clone https://github.com/chetanugemuge/ray-colony-portal.git
cd ray-colony-portal
```

### Step 2: Generate Sample Excel File (Optional)

```bash
# Install Python libraries
pip install pandas openpyxl

# Generate sample data
python generate_sample_excel.py
```

This creates `ray-colony-sample.xlsx` in the project root.

### Step 3: Install Backend Dependencies

```bash
cd backend
npm install
```

This installs:
- `express` - Web framework
- `multer` - File upload handling
- `xlsx` - Excel file parsing
- `cors` - Cross-origin requests
- `body-parser` - Request parsing
- `dotenv` - Environment variables

### Step 4: Install Frontend Dependencies

```bash
cd ../frontend
npm install
```

This installs:
- `react` - UI framework
- `react-dom` - React DOM
- `axios` - HTTP client
- `chart.js` - Charting library
- `react-chartjs-2` - Chart components
- `react-icons` - Icon library

---

## Running the Application

### Option 1: Run Both Servers (Recommended)

**Terminal 1 - Start Backend Server:**
```bash
cd backend
npm start
```

Expected output:
```
🚀 Ray Colony Portal Backend Server running on http://localhost:5000
📊 API endpoints available at http://localhost:5000/api/*
```

**Terminal 2 - Start Frontend:**
```bash
cd frontend
npm start
```

The application will automatically open at `http://localhost:3000`

### Option 2: Development Mode with Auto-reload

**Backend (with nodemon):**
```bash
cd backend
npm run dev
```

**Frontend (already uses auto-reload):**
```bash
cd frontend
npm start
```

---

## Generating Sample Data

### Using Python Script

**Create file:** `generate_sample_excel.py`

```python
import pandas as pd

# 1. MEMBERS DATA
members_data = [
    {"Member ID": 1, "Name": "Raj Kumar", "Age": 35, "Building Number": "A", "Flat Number": 101, "Phone": "9876543210", "Email": "raj.kumar@email.com"},
    {"Member ID": 2, "Name": "Priya Singh", "Age": 28, "Building Number": "A", "Flat Number": 102, "Phone": "9876543211", "Email": "priya.singh@email.com"},
    {"Member ID": 3, "Name": "Amit Patel", "Age": 42, "Building Number": "B", "Flat Number": 201, "Phone": "9876543212", "Email": "amit.patel@email.com"},
    {"Member ID": 4, "Name": "Neha Verma", "Age": 32, "Building Number": "B", "Flat Number": 202, "Phone": "9876543213", "Email": "neha.verma@email.com"},
    {"Member ID": 5, "Name": "Vikram Sharma", "Age": 45, "Building Number": "A", "Flat Number": 103, "Phone": "9876543214", "Email": "vikram.sharma@email.com"},
]

# 2. VEHICLES DATA
vehicles_data = [
    {"Vehicle ID": "V1", "Member ID": 1, "Vehicle Type": "Car", "Vehicle Number": "MH04AB1234", "Brand": "Maruti", "Model": "Swift", "Year": 2020},
    {"Vehicle ID": "V2", "Member ID": 2, "Vehicle Type": "Bike", "Vehicle Number": "MH04AB1235", "Brand": "Honda", "Model": "Activa", "Year": 2019},
]

# 3. SERVICES DATA
services_data = [
    {"Service ID": "S1", "Member ID": 1, "Service Type": "TV", "Provider": "Dish TV", "Monthly Cost": 300, "Renewal Date": "2026-07-15"},
    {"Service ID": "S2", "Member ID": 2, "Service Type": "WiFi", "Provider": "Airtel", "Monthly Cost": 799, "Renewal Date": "2026-08-10"},
]

# 4. SECURITY GUARDS DATA
guards_data = [
    {"Guard ID": "G1", "Name": "Mohan Kumar", "Shift": "Morning", "Phone": "8765432101", "Experience": 5, "Status": "Active"},
    {"Guard ID": "G2", "Name": "Rajesh Singh", "Shift": "Evening", "Phone": "8765432102", "Experience": 8, "Status": "Active"},
]

# 5. AMENITIES DATA
amenities_data = [
    {"Amenity ID": "A1", "Member ID": 1, "Amenity Type": "TV", "Quantity": 1, "Purchase Date": "2020-01-15", "Condition": "Good"},
    {"Amenity ID": "A2", "Member ID": 1, "Amenity Type": "Sofa", "Quantity": 2, "Purchase Date": "2021-06-20", "Condition": "Good"},
]

# Create Excel file
with pd.ExcelWriter('ray-colony-sample.xlsx', engine='openpyxl') as writer:
    pd.DataFrame(members_data).to_excel(writer, sheet_name='Members', index=False)
    pd.DataFrame(vehicles_data).to_excel(writer, sheet_name='Vehicles', index=False)
    pd.DataFrame(services_data).to_excel(writer, sheet_name='Services', index=False)
    pd.DataFrame(guards_data).to_excel(writer, sheet_name='Security Guards', index=False)
    pd.DataFrame(amenities_data).to_excel(writer, sheet_name='Amenities', index=False)

print("✅ Ray Colony sample Excel file created successfully!")
```

**Run it:**
```bash
python generate_sample_excel.py
```

---

## Usage Guide

### Step 1: Upload Excel File

1. Click the **"📤 Upload Excel"** button in the top-right corner
2. Select your Excel file (must be `.xlsx` or `.xls`)
3. Wait for the success message
4. Data loads and charts update automatically

### Step 2: View Dashboard

1. Navigate to **Dashboard** tab
2. See summary statistics:
   - Total Members
   - Total Vehicles
   - Active Services
   - Security Guards
   - Amenities
3. View interactive charts:
   - Members by Building (Bar chart)
   - Vehicle Types Distribution (Pie chart)
   - Services Distribution (Doughnut chart)
   - Guards by Shift (Bar chart)
   - Member Age Distribution (Line chart)
   - Amenities Usage (Bar chart)

### Step 3: Browse Members

1. Click **Members** tab
2. Search by name, email, or phone
3. Filter by building
4. Click **Details** button to see:
   - Personal information
   - Vehicles owned
   - Services subscribed
   - Amenities used

### Step 4: View Other Data

- **Vehicles**: Complete registry with brand, model, year
- **Services**: TV/WiFi subscribers with renewal dates
- **Security**: Guard schedule and shift information
- **Amenities**: Furniture, TV, and other items tracking

### Step 5: Real-time Updates

1. Modify data in your Excel file
2. Re-upload the updated file
3. Charts refresh automatically every 5 seconds

---

## API Documentation

### Base URL
```
http://localhost:5000/api
```

### Endpoints

#### Health Check
```
GET /api/health
```
Response:
```json
{
  "status": "Server is running",
  "timestamp": "2026-06-16T10:30:00.000Z"
}
```

#### Upload Excel File
```
POST /api/upload
Content-Type: multipart/form-data
```
Body: `file` (Excel file)

Response:
```json
{
  "success": true,
  "message": "File uploaded and processed successfully",
  "data": {
    "membersCount": 10,
    "vehiclesCount": 10,
    "servicesCount": 10,
    "guardsCount": 5,
    "amenitiesCount": 12
  }
}
```

#### Get All Members
```
GET /api/members
```
Response:
```json
[
  {
    "Member ID": 1,
    "Name": "Raj Kumar",
    "Age": 35,
    "Building Number": "A",
    "Flat Number": 101,
    "Phone": "9876543210",
    "Email": "raj.kumar@email.com"
  }
]
```

#### Get Member Details
```
GET /api/member/:id
```
Response:
```json
{
  "member": { ...member data },
  "vehicles": [ ...vehicles ],
  "services": [ ...services ],
  "amenities": [ ...amenities ]
}
```

#### Get Vehicles
```
GET /api/vehicles
```

#### Get Services
```
GET /api/services
```

#### Get Guards
```
GET /api/guards
```

#### Get Amenities
```
GET /api/amenities
```

#### Get Analytics
```
GET /api/analytics
```
Response:
```json
{
  "summary": {
    "totalMembers": 10,
    "totalVehicles": 10,
    "totalServices": 10,
    "totalGuards": 5,
    "totalAmenities": 12
  },
  "membersByBuilding": { "A": 4, "B": 3, "C": 3 },
  "vehiclesByType": { "Car": 6, "Bike": 3, "Scooter": 1 },
  "servicesByType": { "TV": 5, "WiFi": 5 },
  "guardsByShift": { "Morning": 2, "Evening": 2, "Night": 1 },
  "amenitiesByType": { "TV": 3, "Sofa": 2, "Furniture": 4, "Dining Table": 2, "AUA Guard": 1 },
  "ageDistribution": { "0-18": 0, "19-30": 3, "31-45": 4, "46-60": 2, "60+": 1 }
}
```

---

## Troubleshooting

### Issue: "Port 5000 already in use"

**Solution:**
```bash
# Find process using port 5000
# On Windows:
netstat -ano | findstr :5000
taskkill /PID <PID> /F

# On Mac/Linux:
lsof -ti:5000 | xargs kill -9
```

### Issue: "Cannot find module 'express'"

**Solution:**
```bash
cd backend
rm -rf node_modules package-lock.json
npm install
```

### Issue: "Excel file not uploading"

**Checklist:**
- File is in `.xlsx` or `.xls` format
- File size is less than 10MB
- Sheet names match exactly:
  - "Members"
  - "Vehicles"
  - "Services"
  - "Security Guards"
  - "Amenities"
- Column headers are correct

### Issue: "Charts not displaying"

**Solution:**
1. Open browser DevTools (F12)
2. Check Console for errors
3. Clear browser cache (Ctrl+Shift+Delete)
4. Hard refresh (Ctrl+F5)
5. Restart both servers

### Issue: "CORS error"

**Solution:**
- Ensure backend is running on port 5000
- Ensure frontend is running on port 3000
- Check that both are connected to the same network

### Issue: "Cannot connect to backend"

**Solution:**
```bash
# Check if backend is running
curl http://localhost:5000/api/health

# If not working, restart:
cd backend
npm start
```

---

## Deployment

### Deploy Frontend

**Build for production:**
```bash
cd frontend
npm run build
```

Deploy to:
- **Vercel**: Push to GitHub, connect Vercel, auto-deploys
- **Netlify**: Drag-drop `build` folder
- **GitHub Pages**: `npm run build && npm run deploy`

### Deploy Backend

**Prepare for production:**
```bash
cd backend
NODE_ENV=production npm start
```

Deploy to:
- **Heroku**: `git push heroku main`
- **AWS**: Use Elastic Beanstalk or EC2
- **DigitalOcean**: Deploy using App Platform
- **Railway**: Connect GitHub repo, auto-deploys

---

## File Structure Explanation

```
ray-colony-portal/
├── backend/
│   ├── server.js              # Main Express server
│   ├── package.json           # Backend dependencies
│   ├── uploads/               # Uploaded Excel files stored here
│   └── .gitignore
├── frontend/
│   ├── public/
│   │   └── index.html         # HTML template
│   ├── src/
│   │   ├── components/        # Reusable React components
│   │   │   ├── Header.js      # Navigation header
│   │   │   ├── Header.css
│   │   │   ├── ChartCard.js   # Chart wrapper component
│   │   │   ├── ChartCard.css
│   │   │   ├── StatCard.js    # Statistics card component
│   │   │   └── StatCard.css
│   │   ├── pages/             # Page components
│   │   │   ├── Dashboard.js   # Main dashboard
│   │   │   ├── Dashboard.css
│   │   │   ├── MembersPage.js # Members directory
│   │   │   ├── VehiclesPage.js
│   │   │   ├── ServicesPage.js
│   │   │   ├── GuardsPage.js
│   │   │   ├── AmenitiesPage.js
│   │   │   └── DataPage.css   # Shared styles for data pages
│   │   ├── App.js             # Main app component
│   │   ├── App.css
│   │   ├── index.js           # React entry point
│   │   └── index.css          # Global styles
│   ├── package.json           # Frontend dependencies
│   └── .gitignore
├── dummy-data/
│   └── README.md              # Sample data information
├── generate_sample_excel.py   # Python script to generate sample data
├── SETUP_GUIDE.md             # This file
├── README.md                  # Project overview
└── .gitignore
```

---

## Next Steps

1. ✅ Clone repository
2. ✅ Install dependencies
3. ✅ Generate sample data
4. ✅ Run both servers
5. ✅ Upload Excel file
6. ✅ Explore dashboard
7. ✅ Try different views
8. ✅ Customize as needed

---

**Need help?** Check the README.md or create an issue on GitHub!