"""
Setup script for CompSurv - Survey Compilation Tool
This script helps install required dependencies and set up the environment
"""

import subprocess
import sys
import os

def install_package(package):
    """Install a package using pip"""
    try:
        subprocess.check_call([sys.executable, "-m", "pip", "install", package])
        print(f"✅ Successfully installed {package}")
        return True
    except subprocess.CalledProcessError as e:
        print(f"❌ Error installing {package}: {e}")
        return False

def check_dependencies():
    """Check if required packages are installed"""
    required_packages = [
        "streamlit",
        "pandas", 
        "openpyxl",
        "numpy"
    ]
    
    missing_packages = []
    
    for package in required_packages:
        try:
            __import__(package)
            print(f"✅ {package} is installed")
        except ImportError:
            print(f"❌ {package} is missing")
            missing_packages.append(package)
    
    return missing_packages

def main():
    """Main setup function"""
    print("🏗️  CompSurv Setup")
    print("=" * 50)
    
    # Check Python version
    python_version = sys.version_info
    print(f"Python version: {python_version.major}.{python_version.minor}.{python_version.micro}")
    
    if python_version.major < 3 or (python_version.major == 3 and python_version.minor < 8):
        print("⚠️  Warning: Python 3.8+ is recommended for best compatibility")
    
    # Check current directory
    current_dir = os.getcwd()
    print(f"Current directory: {current_dir}")
    
    # Check if we're in the right directory
    required_files = ["compsurvey_calculations.py", "compsurvey_app.py", "excel_generator.py"]
    missing_files = [f for f in required_files if not os.path.exists(f)]
    
    if missing_files:
        print(f"❌ Missing required files: {missing_files}")
        print("Please run this script from the CompSurvQoder directory")
        return False
    
    print("✅ All required files found")
    
    # Check dependencies
    print("\n📦 Checking dependencies...")
    missing_packages = check_dependencies()
    
    if missing_packages:
        print(f"\n📥 Installing missing packages: {missing_packages}")
        
        for package in missing_packages:
            if not install_package(package):
                print(f"❌ Failed to install {package}")
                return False
    
    print("\n✅ All dependencies satisfied!")
    
    # Test import of main modules
    print("\n🧪 Testing module imports...")
    try:
        from compsurvey_calculations import SurveyCalculator
        print("✅ compsurvey_calculations module OK")
        
        from excel_generator import ExcelGenerator
        print("✅ excel_generator module OK")
        
        import streamlit
        print("✅ streamlit module OK")
        
    except Exception as e:
        print(f"❌ Error importing modules: {e}")
        return False
    
    print("\n🎉 Setup completed successfully!")
    print("\n📋 Next steps:")
    print("1. Run the application with:")
    print("   streamlit run compsurvey_app.py")
    print("\n2. Or test the calculation engine with:")
    print("   python compsurvey_calculations.py")
    print("\n3. Or test Excel generation with:")
    print("   python excel_generator.py")
    
    return True

if __name__ == "__main__":
    success = main()
    if not success:
        print("\n❌ Setup failed. Please check the errors above.")
        sys.exit(1)
    else:
        print("\n✅ Setup completed successfully!")