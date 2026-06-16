# Ray Colony Dynamic Portal

A comprehensive web application for managing Ray Colony information with real-time Excel-based data visualization and automated graph updates.

## 🎯 Features

- **Excel Upload**: Upload Excel files containing society member information
- **Real-time Dashboard**: Displays all society data in interactive charts and graphs
- **Auto-Refresh**: Automatically updates graphs when Excel data changes (every 5 seconds)
- **Multi-view Analytics**:
  - Members by Building
  - Vehicle Information & Registry
  - TV/WiFi Recharge Usage & Subscribers
  - Security Guards Details & Shift Schedule
  - Personal Information Directory
  - Amenities Usage (Furniture, TV, Sofa, AUA Guard, Dining Table, etc.)
  - Member Demographics & Age Distribution

## 🛠 Tech Stack

- **Frontend**: React 18, Chart.js, Axios
- **Backend**: Node.js, Express, Multer, xlsx
- **File Storage**: Local Excel processing
- **Database**: JSON-based storage (expandable to MongoDB)

## 📁 Project Structure

```
ray-colony-portal/
├── backend/                 # Express server & APIs
│   ├── server.js           # Main server file
│   ├── uploads/            # Uploaded Excel files
│   ├── package.json        # Backend dependencies
│   └── .gitignore
├── frontend/               # React application
│   ├── public/
│   │   └── index.html
│   ├── src/
│   │   ├── components/     # Reusable components
│   │   │   ├── Header.js
│   │   │   ├── ChartCard.js
│   │   │   └── StatCard.js
│   │   ├── pages/          # Page components
│   │   │   ├── Dashboard.js
│   │   │   ├── MembersPage.js
│   │   │   ├── VehiclesPage.js
│   │   │   ├── ServicesPage.js
│   │   │   ├── GuardsPage.js
│   │   │   └── AmenitiesPage.js
│   │   ├── App.js
│   │   └── index.js
│   ├── package.json        # Frontend dependencies
│   └── .gitignore
├── dummy-data/             # Sample Excel files
│   ├── README.md
│   └── ray-colony-sample.xlsx (generate using Python script)
├── SETUP_GUIDE.md          # Detailed setup instructions
├── .gitignore
└── README.md
```

## 🚀 Quick Start

### Prerequisites
- Node.js (v14+)
- npm or yarn
- Python 3.6+ (for generating sample Excel file)

### Installation

**1. Clone the repository**
```bash
git clone https://github.com/chetanugemuge/ray-colony-portal.git
cd ray-colony-portal
```

**2. Generate Sample Excel File**
```bash
pip install pandas openpyxl
python generate_sample_excel.py
```
This creates `ray-colony-sample.xlsx` with dummy data.

**3. Install Backend Dependencies**
```bash
cd backend
npm install
```

**4. Install Frontend Dependencies**
```bash
cd ../frontend
npm install
```

### Running the Application

**Terminal 1 - Start Backend Server:**
```bash
cd backend
npm start
```
Server runs on `http://localhost:5000`

**Terminal 2 - Start Frontend:**
```bash
cd frontend
npm start
```
Application opens on `http://localhost:3000`

## 📊 Dashboard Views

1. **Overview Dashboard** 📊
   - Total members count
   - Total vehicles
   - Active services
   - Security guards count
   - Total amenities
   - Interactive charts and graphs

2. **Members Directory** 👥
   - Search and filter members
   - View detailed member information
   - See member's vehicles, services, amenities

3. **Vehicles Registry** 🚗
   - Complete vehicle information
   - Vehicle type distribution
   - Search by vehicle number or brand

4. **Services & Subscriptions** 📡
   - TV subscribers
   - WiFi subscribers
   - Service providers and renewal dates
   - Monthly costs

5. **Security Guards** 👮
   - Guard schedule by shift
   - Contact information
   - Experience and status

6. **Amenities Usage** 🛋️
   - Furniture tracking
   - TV inventory
   - Sofa tracking
   - AUA Guard records
   - Dining table inventory

## 📤 How to Use

### 1. Upload Excel File
- Click the **"📤 Upload Excel"** button in the header
- Select your Excel file
- Wait for success message
- Graphs automatically refresh

### 2. View Data
- Navigate through different tabs using the navigation bar
- View interactive charts on the dashboard
- Search and filter data on individual pages

### 3. Real-time Updates
- Modify data in your Excel file
- Re-upload the updated file
- Graphs refresh automatically every 5 seconds

## 📋 Excel File Format

The Excel file should contain these sheets:

### Sheet 1: Members
| Column | Type | Example |
|--------|------|----------|
| Member ID | Number | 1 |
| Name | Text | Raj Kumar |
| Age | Number | 35 |
| Building Number | Text | A |
| Flat Number | Number | 101 |
| Phone | Text | 9876543210 |
| Email | Text | raj@email.com |

### Sheet 2: Vehicles
| Column | Type | Example |
|--------|------|----------|
| Vehicle ID | Text | V1 |
| Member ID | Number | 1 |
| Vehicle Type | Text | Car |
| Vehicle Number | Text | MH04AB1234 |
| Brand | Text | Maruti |
| Model | Text | Swift |
| Year | Number | 2020 |

### Sheet 3: Services
| Column | Type | Example |
|--------|------|----------|
| Service ID | Text | S1 |
| Member ID | Number | 1 |
| Service Type | Text | TV |
| Provider | Text | Dish TV |
| Monthly Cost | Number | 300 |
| Renewal Date | Date | 2026-07-15 |

### Sheet 4: Security Guards
| Column | Type | Example |
|--------|------|----------|
| Guard ID | Text | G1 |
| Name | Text | Mohan Kumar |
| Shift | Text | Morning |
| Phone | Text | 8765432101 |
| Experience | Number | 5 |
| Status | Text | Active |

### Sheet 5: Amenities
| Column | Type | Example |
|--------|------|----------|
| Amenity ID | Text | A1 |
| Member ID | Number | 1 |
| Amenity Type | Text | TV |
| Quantity | Number | 1 |
| Purchase Date | Date | 2020-01-15 |
| Condition | Text | Good |

## 🔌 API Endpoints

| Method | Endpoint | Description |
|--------|----------|-------------|
| GET | `/api/health` | Server health check |
| POST | `/api/upload` | Upload Excel file |
| GET | `/api/members` | Get all members |
| GET | `/api/member/:id` | Get specific member details |
| GET | `/api/vehicles` | Get all vehicles |
| GET | `/api/services` | Get all services |
| GET | `/api/guards` | Get all security guards |
| GET | `/api/amenities` | Get all amenities |
| GET | `/api/analytics` | Get analytics data for charts |
| GET | `/api/data` | Get all current data |

## 🎨 Features Highlight

✅ **Beautiful UI**: Modern gradient design with smooth animations  
✅ **Responsive Design**: Works on desktop, tablet, and mobile  
✅ **Real-time Updates**: Auto-refresh every 5 seconds  
✅ **Interactive Charts**: Bar, Pie, Line, and Doughnut charts  
✅ **Search & Filter**: Find data quickly  
✅ **Detailed Views**: Drill down into member details  
✅ **Error Handling**: Graceful error messages  
✅ **Loading States**: Visual feedback during operations  

## 🔧 Troubleshooting

### Port Already in Use
```bash
# Kill process on port 5000 (Backend)
# On Windows:
netstat -ano | findstr :5000
taskkill /PID <PID> /F

# On Mac/Linux:
lsof -ti:5000 | xargs kill -9
```

### Excel File Not Uploading
- Ensure file is in `.xlsx` or `.xls` format
- Check file size (max 10MB)
- Verify sheet names match exactly (case-sensitive)
- Check column headers are correct

### Charts Not Displaying
- Verify data is in correct format
- Check browser console for errors (F12)
- Clear browser cache (Ctrl+Shift+Delete)
- Restart both frontend and backend

### CORS Errors
- Ensure backend is running on port 5000
- Check frontend can reach backend at `http://localhost:5000`

## 📚 Sample Data Generation

A Python script is included to generate sample data:

```bash
pip install pandas openpyxl
python generate_sample_excel.py
```

This creates `ray-colony-sample.xlsx` with:
- 10 sample members
- 10 vehicles
- 10 services (TV/WiFi)
- 5 security guards
- 12 amenities

## 🚀 Future Enhancements

- Database integration (MongoDB)
- User authentication & role-based access
- Data export functionality (PDF, CSV)
- Historical data tracking
- Email notifications
- Mobile app
- Advanced filtering & search
- Report generation
- Backup & restore functionality
- Multi-user support

## 📄 License

MIT License - Free to use and modify

## 🤝 Contributing

Contributions are welcome! Please:
1. Fork the repository
2. Create a feature branch
3. Commit your changes
4. Push to the branch
5. Create a Pull Request

## 💬 Support

For issues and questions, please create an issue in the GitHub repository.

---

**Version**: 1.0.0  
**Last Updated**: 2026-06-16  
**Created By**: Chetanu Gemuge