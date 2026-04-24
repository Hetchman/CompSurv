# CompSurv - Survey Compilation Tool

CompSurv is a professional survey compilation tool designed for Kenyan survey standards. It automates the creation of survey compilation documents following the requirements of the Director of Surveys.

## Features

###  Core Functionality
- **Ray-Trace Calculations**: Automatic bearing swing and scale factor computation
- **Coordinate Adjustments**: Full ray-trace adjustment with misclosure analysis
- **Area Calculations**: Shoelace formula implementation for accurate area computation
- **Excel Generation**: Professional Excel documents matching Kenyan survey standards

###  Survey Calculations
- Bearing conversions (DMS ↔ Decimal degrees)
- Coordinate propagation and adjustment
- Misclosure analysis and tolerance checking
- Quality assessment and validation

###  Excel Output (10 Sheets)
1. Index to Computations
2. Surveyor's Report
3. Final Coordinate List
4. Ray-Trace Computations
5. Ray-Trace Bearing Sheet
6. Theoretical Layout Computations
7. Field Search and Field Placings Data
8. Demonstration Checks
9. Consistency Checks
10. Area Computations

###  User Interface
- Clean, intuitive Streamlit web interface
- Step-by-step workflow guidance
- Real-time calculation updates
- Session save/load functionality
- Progress tracking

## Screenshots
![CompSurv 1](./assets/Compsurv_1.PNG)
![CompSurv 2](./assets/Compsurv_2.PNG)


## Installation

### Prerequisites
- Python 3.8 or higher
- Conda environment (recommended: 'geo' environment)

### Quick Setup
1. Clone or download the project files
2. Navigate to the project directory
3. Run the setup script:
```bash
conda activate <venv>  # your preferred environment
python setup_compsurvey.py
```

### Manual Installation
If you prefer manual installation:
```bash
pip install streamlit pandas openpyxl numpy
```

## Usage

### Running the Application
```bash
conda activate <venv>
streamlit run compsurvey_app.py
```

### Step-by-Step Workflow

#### 1. Project Details
- Enter project name, L.R. number, surveyor name, and date
- This information will be included in the Excel report

#### 2. Control Points
- Add at least 2 known control points with coordinates
- Specify point types (I.P.C Old, I.P. Old, I.P New, etc.)
- Include descriptions (e.g., F/R numbers)

#### 3. Traverse Data
- Enter traverse segments connecting points
- Input bearings in degrees, minutes, seconds format
- Specify distances in meters
- Build traverse network from control point to control point

#### 4. Boundary Points
- Define parcel boundary for area calculation
- Select points in sequential order
- Minimum 3 points required for area computation

#### 5. Ray-Trace Results
- Review calculated bearing swing and scale factor
- Check misclosure values and tolerance compliance
- Verify final adjusted coordinates
- View area calculations

#### 6. Export
- Generate professional Excel compilation document
- Save/load session data for later use
- Download complete survey compilation

## Example Data

The application includes test data based on the provided Excel template:

### Control Points
- **1865S**: N=-139886.140, E=-21829.672 (I.P.C Old)
- **E7**: N=-139805.13, E=-21799.36 (I.P. Old)

### Traverse Network
- 1865S → Bn1: 284°54'57", 19.088m
- Bn1 → Bn2: 28°16'43", 31.350m
- Bn2 → Bn3: 77°33'45", 48.749m
- Bn3 → Bn4: 323°14'36", 40.374m
- Bn4 → E7: 62°13'38", 11.960m

### Expected Results
- **Bearing Swing**: ~0°05'32"
- **Scale Factor**: ~1.00027234
- **Area**: ~2589.3741 m² = 0.2589 Ha

## File Structure

```
CompSurvQoder/
├── compsurvey_calculations.py  # Core calculation engine
├── compsurvey_app.py          # Streamlit web application
├── excel_generator.py         # Excel template generator
├── setup_compsurvey.py        # Setup and installation script
├── README.md                  # This file
├── Lease Renewal _ 209_1865.xlsx  # Reference Excel template
└── Nairobi Block 41_67 Revised.xlsx  # Additional reference
```

## Technical Details

### Calculation Engine (`compsurvey_calculations.py`)
- **Point Class**: Represents survey points with coordinates and metadata
- **TraverseSegment Class**: Represents bearing and distance between points
- **SurveyCalculator Class**: Main calculation engine
- **RayTraceResults Class**: Results container for adjustments

### Key Algorithms
1. **Ray-Trace Adjustment**: 
   - Calculates bearing swing between theoretical and known bearings
   - Computes scale factor from distance comparison
   - Applies adjustments to intermediate points

2. **Area Calculation**:
   - Implements shoelace formula for polygon area
   - Handles coordinate cross-multiplication
   - Returns area in both m² and hectares

3. **Coordinate Transformations**:
   - DMS to decimal degree conversion
   - Bearing normalization (0-360°)
   - Coordinate propagation using trigonometry

### Excel Generation (`excel_generator.py`)
- Uses `openpyxl` for Excel file creation
- Maintains professional formatting and styling
- Populates all 10 required sheets with calculated data
- Preserves Kenyan survey standard layouts

## Quality Standards

### Tolerance Checking
- Default tolerance: 1:5000 for urban surveys
- Automatic misclosure validation
- Visual indicators for compliance

### Coordinate System
- Referenced to Equator and 37°E
- UTM Zone 37S projection
- Coordinates in meters

### Professional Standards
- Follows Kenyan Survey Act (Cap 299)
- Compatible with Director of Surveys requirements
- Maintains audit trail of calculations

## Troubleshooting

### Common Issues

1. **Import Errors**
   - Ensure all dependencies are installed
   - Run `python setup_compsurvey.py` to check setup

2. **Calculation Errors**
   - Verify at least 2 control points are provided
   - Check traverse network connectivity
   - Ensure distances are positive values

3. **Excel Generation Issues**
   - Confirm openpyxl is installed
   - Check file permissions for output directory

4. **Large Misclosure**
   - Review field measurements for errors
   - Check coordinate system consistency
   - Verify control point accuracy

### Performance Tips
- Use appropriate coordinate precision (3 decimal places for meters)
- Keep traverse networks reasonably sized
- Save sessions frequently for complex projects

## Support and Development

### Features in Development
- Advanced error correction algorithms
- Additional coordinate system support
- Enhanced visualization capabilities
- Batch processing for multiple parcels

### Contributing
This tool is designed for professional surveying use. Feedback and suggestions for improvements are welcome.

### License
Developed for educational and professional surveying purposes.

## Acknowledgments

Based on Kenyan survey compilation standards and practices. Reference templates provided include examples from Lease Renewal surveys and demonstrate proper formatting and calculation methods.

---

**CompSurv** - Making survey compilation efficient, accurate, and professional.