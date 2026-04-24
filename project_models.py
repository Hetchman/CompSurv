"""
Project data models for CompSurv Survey Compilation Tool.
Handles project persistence using Excel files as the storage mechanism.
"""

from dataclasses import dataclass, field
from datetime import datetime
from typing import List, Optional, Dict, Any
import uuid
import os
from pathlib import Path


@dataclass
class ProjectInfo:
    """Core project information and metadata."""
    project_id: str
    name: str
    lr_number: str = ""
    surveyor_name: str = ""
    locality: str = ""
    authority: str = ""
    datum: str = "Equator and 37°E"
    requirement: str = ""
    created_date: datetime = field(default_factory=datetime.now)
    last_modified: datetime = field(default_factory=datetime.now)
    
    def __post_init__(self):
        """Validate project info after initialization."""
        if not self.project_id.strip():
            raise ValueError("Project ID cannot be empty")
        if not self.name.strip():
            raise ValueError("Project name cannot be empty")
    
    def to_dict(self) -> Dict[str, Any]:
        """Convert to dictionary for serialization."""
        return {
            'project_id': self.project_id,
            'name': self.name,
            'lr_number': self.lr_number,
            'surveyor_name': self.surveyor_name,
            'locality': self.locality,
            'authority': self.authority,
            'datum': self.datum,
            'requirement': self.requirement,
            'created_date': self.created_date.isoformat(),
            'last_modified': self.last_modified.isoformat()
        }
    
    @classmethod
    def from_dict(cls, data: Dict[str, Any]) -> 'ProjectInfo':
        """Create instance from dictionary."""
        created_date = datetime.fromisoformat(data.get('created_date', datetime.now().isoformat()))
        last_modified = datetime.fromisoformat(data.get('last_modified', datetime.now().isoformat()))
        
        return cls(
            project_id=data['project_id'],
            name=data['name'],
            lr_number=data.get('lr_number', ''),
            surveyor_name=data.get('surveyor_name', ''),
            locality=data.get('locality', ''),
            authority=data.get('authority', ''),
            datum=data.get('datum', 'Equator and 37°E'),
            requirement=data.get('requirement', ''),
            created_date=created_date,
            last_modified=last_modified
        )


@dataclass
class SurveyProject:
    """Complete survey project containing all data and calculations."""
    info: ProjectInfo
    known_points: List = field(default_factory=list)  # List of Point objects
    traverse_segments: List = field(default_factory=list)  # List of TraverseSegment objects
    placing_points: List = field(default_factory=list)  # List of PlacingPoint objects
    placing_pairs: List[Dict[str, str]] = field(default_factory=list)  # Base -> placing point pairs
    boundary_points: List[str] = field(default_factory=list)  # List of point names
    ray_trace_results: Optional[Any] = None  # RayTraceResults object
    
    def __post_init__(self):
        """Initialize project after creation."""
        if not isinstance(self.info, ProjectInfo):
            raise ValueError("Project info must be a ProjectInfo instance")
        
        # Update last modified time
        self.info.last_modified = datetime.now()
    
    def add_known_point(self, point):
        """Add a known control point to the project."""
        # Check for duplicates
        existing_names = [p.name for p in self.known_points]
        if point.name in existing_names:
            raise ValueError(f"Point {point.name} already exists")
        
        self.known_points.append(point)
        self.info.last_modified = datetime.now()
    
    def add_traverse_segment(self, segment):
        """Add a traverse segment to the project."""
        self.traverse_segments.append(segment)
        self.info.last_modified = datetime.now()
    
    def add_placing_point(self, placing_point):
        """Add a placing point to the project."""
        # Check for duplicates
        existing_names = [p.name for p in self.placing_points]
        if placing_point.name in existing_names:
            raise ValueError(f"Placing point {placing_point.name} already exists")
        
        self.placing_points.append(placing_point)
        self.info.last_modified = datetime.now()
    
    def set_boundary_points(self, boundary_points: List[str]):
        """Set the boundary points for area calculation."""
        self.boundary_points = boundary_points.copy()
        self.info.last_modified = datetime.now()

    def set_placing_pairs(self, placing_pairs: List[Dict[str, str]]):
        """Set placing data point pairs."""
        self.placing_pairs = [pair.copy() for pair in placing_pairs]
        self.info.last_modified = datetime.now()
    
    def update_ray_trace_results(self, results):
        """Update the ray-trace calculation results."""
        self.ray_trace_results = results
        self.info.last_modified = datetime.now()
    
    def get_point_count(self) -> Dict[str, int]:
        """Get count of different point types."""
        return {
            'known_points': len(self.known_points),
            'traverse_segments': len(self.traverse_segments),
            'placing_points': len(self.placing_points),
            'boundary_points': len(self.boundary_points)
        }
    
    def is_ready_for_calculation(self) -> bool:
        """Check if project has sufficient data for ray-trace calculations."""
        return (len(self.known_points) >= 2 and 
                len(self.traverse_segments) > 0)
    
    def is_ready_for_area_calculation(self) -> bool:
        """Check if project has sufficient data for area calculations."""
        return len(self.boundary_points) >= 3
    
    def to_dict(self) -> Dict[str, Any]:
        """Convert project to dictionary for serialization."""
        return {
            'info': self.info.to_dict(),
            'known_points': [
                {
                    'name': p.name,
                    'northing': p.northing,
                    'easting': p.easting,
                    'point_type': p.point_type,
                    'description': p.description
                } for p in self.known_points
            ],
            'traverse_segments': [
                {
                    'from_point': s.from_point,
                    'to_point': s.to_point,
                    'bearing_deg': s.bearing_deg,
                    'bearing_min': s.bearing_min,
                    'bearing_sec': s.bearing_sec,
                    'distance': s.distance
                } for s in self.traverse_segments
            ],
            'placing_points': [
                {
                    'name': p.name,
                    'northing': p.northing,
                    'easting': p.easting,
                    'point_type': p.point_type,
                    'description': p.description
                } for p in self.placing_points
            ],
            'placing_pairs': [
                {
                    'from_point': pair.get('from_point', ''),
                    'to_point': pair.get('to_point', '')
                } for pair in self.placing_pairs
            ],
            'boundary_points': self.boundary_points.copy(),
            'ray_trace_results': self.ray_trace_results.__dict__ if self.ray_trace_results else None
        }


class ProjectManager:
    """Manager class for project operations and Excel-based persistence."""
    
    def __init__(self, projects_directory: str = "projects"):
        """Initialize project manager with specified directory."""
        self.projects_directory = Path(projects_directory)
        self.projects_directory.mkdir(exist_ok=True)
        
        # Main projects index file
        self.projects_index_file = self.projects_directory / "projects_index.xlsx"
        
        # Initialize index file if it doesn't exist
        if not self.projects_index_file.exists():
            self._initialize_index_file()
    
    def _initialize_index_file(self):
        """Create the projects index Excel file."""
        import openpyxl
        from openpyxl import Workbook
        
        workbook = Workbook()
        worksheet = workbook.active
        worksheet.title = "Projects"
        
        # Create header row
        headers = [
            "project_id", "name", "lr_number", "surveyor_name", 
            "locality", "authority", "datum", "requirement",
            "created_date", "last_modified", "file_path"
        ]
        
        for col, header in enumerate(headers, 1):
            worksheet.cell(row=1, column=col, value=header)
        
        workbook.save(self.projects_index_file)
        workbook.close()
    
    def create_project(self, name: str, lr_number: str = "", surveyor_name: str = "", 
                      locality: str = "", authority: str = "", requirement: str = "") -> SurveyProject:
        """Create a new survey project."""
        project_id = str(uuid.uuid4())
        
        # Create project info
        project_info = ProjectInfo(
            project_id=project_id,
            name=name,
            lr_number=lr_number,
            surveyor_name=surveyor_name,
            locality=locality,
            authority=authority,
            requirement=requirement
        )
        
        # Create project
        project = SurveyProject(info=project_info)
        
        # Save project
        self.save_project(project)
        
        return project
    
    def save_project(self, project: SurveyProject):
        """Save project to Excel file and update index."""
        # Create project file path
        safe_name = "".join(c for c in project.info.name if c.isalnum() or c in (' ', '-', '_')).strip()
        safe_name = safe_name.replace(' ', '_')
        project_filename = f"{safe_name}_{project.info.project_id[:8]}.xlsx"
        project_file_path = self.projects_directory / project_filename
        
        # Save project data to Excel file
        self._save_project_to_excel(project, project_file_path)
        
        # Update projects index
        self._update_projects_index(project, project_filename)
    
    def _save_project_to_excel(self, project: SurveyProject, file_path: Path):
        """Save project data to Excel file using the existing ExcelGenerator structure."""
        import openpyxl
        from openpyxl import Workbook
        
        workbook = Workbook()
        
        # Remove default sheet
        workbook.remove(workbook.active)
        
        # Create project info sheet
        info_sheet = workbook.create_sheet("Project_Info")
        self._write_project_info_sheet(info_sheet, project)
        
        # Create known points sheet
        if project.known_points:
            points_sheet = workbook.create_sheet("Known_Points")
            self._write_known_points_sheet(points_sheet, project.known_points)
        
        # Create traverse segments sheet
        if project.traverse_segments:
            traverse_sheet = workbook.create_sheet("Traverse_Segments")
            self._write_traverse_segments_sheet(traverse_sheet, project.traverse_segments)
        
        # Create placing points sheet
        if project.placing_points:
            placing_sheet = workbook.create_sheet("Placing_Points")
            self._write_placing_points_sheet(placing_sheet, project.placing_points)

        # Create placing pairs sheet
        if project.placing_pairs:
            placing_pairs_sheet = workbook.create_sheet("Placing_Pairs")
            self._write_placing_pairs_sheet(placing_pairs_sheet, project.placing_pairs)
        
        # Create boundary points sheet
        if project.boundary_points:
            boundary_sheet = workbook.create_sheet("Boundary_Points")
            self._write_boundary_points_sheet(boundary_sheet, project.boundary_points)
        
        # Create ray-trace results sheet
        if project.ray_trace_results:
            results_sheet = workbook.create_sheet("Ray_Trace_Results")
            self._write_ray_trace_results_sheet(results_sheet, project.ray_trace_results)
        
        workbook.save(file_path)
        workbook.close()
    
    def _write_project_info_sheet(self, sheet, project: SurveyProject):
        """Write project information to Excel sheet."""
        sheet['A1'] = 'Field'
        sheet['B1'] = 'Value'
        
        info_data = [
            ('Project ID', project.info.project_id),
            ('Name', project.info.name),
            ('L.R. Number', project.info.lr_number),
            ('Surveyor Name', project.info.surveyor_name),
            ('Locality', project.info.locality),
            ('Authority', project.info.authority),
            ('Datum', project.info.datum),
            ('Requirement', project.info.requirement),
            ('Created Date', project.info.created_date.strftime('%Y-%m-%d %H:%M:%S')),
            ('Last Modified', project.info.last_modified.strftime('%Y-%m-%d %H:%M:%S'))
        ]
        
        for row, (field, value) in enumerate(info_data, 2):
            sheet.cell(row=row, column=1, value=field)
            sheet.cell(row=row, column=2, value=value)
    
    def _write_known_points_sheet(self, sheet, known_points):
        """Write known points to Excel sheet."""
        headers = ['Name', 'Northing', 'Easting', 'Point Type', 'Description']
        
        for col, header in enumerate(headers, 1):
            sheet.cell(row=1, column=col, value=header)
        
        for row, point in enumerate(known_points, 2):
            sheet.cell(row=row, column=1, value=point.name)
            sheet.cell(row=row, column=2, value=point.northing)
            sheet.cell(row=row, column=3, value=point.easting)
            sheet.cell(row=row, column=4, value=point.point_type)
            sheet.cell(row=row, column=5, value=point.description)
    
    def _write_traverse_segments_sheet(self, sheet, traverse_segments):
        """Write traverse segments to Excel sheet."""
        headers = ['From Point', 'To Point', 'Bearing Deg', 'Bearing Min', 'Bearing Sec', 'Distance']
        
        for col, header in enumerate(headers, 1):
            sheet.cell(row=1, column=col, value=header)
        
        for row, segment in enumerate(traverse_segments, 2):
            sheet.cell(row=row, column=1, value=segment.from_point)
            sheet.cell(row=row, column=2, value=segment.to_point)
            sheet.cell(row=row, column=3, value=segment.bearing_deg)
            sheet.cell(row=row, column=4, value=segment.bearing_min)
            sheet.cell(row=row, column=5, value=segment.bearing_sec)
            sheet.cell(row=row, column=6, value=segment.distance)
    
    def _write_placing_points_sheet(self, sheet, placing_points):
        """Write placing points to Excel sheet."""
        headers = ['Name', 'Northing', 'Easting', 'Point Type', 'Description']
        
        for col, header in enumerate(headers, 1):
            sheet.cell(row=1, column=col, value=header)
        
        for row, point in enumerate(placing_points, 2):
            sheet.cell(row=row, column=1, value=point.name)
            sheet.cell(row=row, column=2, value=point.northing)
            sheet.cell(row=row, column=3, value=point.easting)
            sheet.cell(row=row, column=4, value=point.point_type)
            sheet.cell(row=row, column=5, value=point.description)

    def _write_placing_pairs_sheet(self, sheet, placing_pairs):
        """Write placing point pairs to Excel sheet."""
        headers = ['From Point', 'To Point']
        
        for col, header in enumerate(headers, 1):
            sheet.cell(row=1, column=col, value=header)
        
        for row, pair in enumerate(placing_pairs, 2):
            sheet.cell(row=row, column=1, value=pair.get('from_point', ''))
            sheet.cell(row=row, column=2, value=pair.get('to_point', ''))
    
    def _write_boundary_points_sheet(self, sheet, boundary_points):
        """Write boundary points to Excel sheet."""
        sheet['A1'] = 'Sequence'
        sheet['B1'] = 'Point Name'
        
        for row, point_name in enumerate(boundary_points, 2):
            sheet.cell(row=row, column=1, value=row - 1)
            sheet.cell(row=row, column=2, value=point_name)
    
    def _write_ray_trace_results_sheet(self, sheet, results):
        """Write ray-trace results to Excel sheet."""
        sheet['A1'] = 'Parameter'
        sheet['B1'] = 'Value'
        
        results_data = [
            ('Bearing Swing (deg)', results.bearing_swing_deg),
            ('Bearing Swing (min)', results.bearing_swing_min),
            ('Bearing Swing (sec)', results.bearing_swing_sec),
            ('Scale Factor', results.scale_factor),
            ('Misclosure North', results.misclosure_north),
            ('Misclosure East', results.misclosure_east)
        ]
        
        for row, (param, value) in enumerate(results_data, 2):
            sheet.cell(row=row, column=1, value=param)
            sheet.cell(row=row, column=2, value=value)
    
    def _update_projects_index(self, project: SurveyProject, filename: str):
        """Update the projects index with project information."""
        import openpyxl
        
        workbook = openpyxl.load_workbook(self.projects_index_file)
        sheet = workbook.active
        
        # Find if project already exists
        project_row = None
        for row in range(2, sheet.max_row + 1):
            if sheet.cell(row=row, column=1).value == project.info.project_id:
                project_row = row
                break
        
        # Add new row if project doesn't exist
        if project_row is None:
            project_row = sheet.max_row + 1
        
        # Update project data
        sheet.cell(row=project_row, column=1, value=project.info.project_id)
        sheet.cell(row=project_row, column=2, value=project.info.name)
        sheet.cell(row=project_row, column=3, value=project.info.lr_number)
        sheet.cell(row=project_row, column=4, value=project.info.surveyor_name)
        sheet.cell(row=project_row, column=5, value=project.info.locality)
        sheet.cell(row=project_row, column=6, value=project.info.authority)
        sheet.cell(row=project_row, column=7, value=project.info.datum)
        sheet.cell(row=project_row, column=8, value=project.info.requirement)
        sheet.cell(row=project_row, column=9, value=project.info.created_date.strftime('%Y-%m-%d %H:%M:%S'))
        sheet.cell(row=project_row, column=10, value=project.info.last_modified.strftime('%Y-%m-%d %H:%M:%S'))
        sheet.cell(row=project_row, column=11, value=filename)
        
        workbook.save(self.projects_index_file)
        workbook.close()
    
    def list_projects(self) -> List[Dict[str, Any]]:
        """List all projects from the index."""
        import openpyxl
        
        try:
            workbook = openpyxl.load_workbook(self.projects_index_file)
            sheet = workbook.active
            
            projects = []
            for row in range(2, sheet.max_row + 1):
                if sheet.cell(row=row, column=1).value:  # Check if project_id exists
                    project_data = {
                        'project_id': sheet.cell(row=row, column=1).value,
                        'name': sheet.cell(row=row, column=2).value or '',
                        'lr_number': sheet.cell(row=row, column=3).value or '',
                        'surveyor_name': sheet.cell(row=row, column=4).value or '',
                        'locality': sheet.cell(row=row, column=5).value or '',
                        'authority': sheet.cell(row=row, column=6).value or '',
                        'datum': sheet.cell(row=row, column=7).value or 'Equator and 37°E',
                        'requirement': sheet.cell(row=row, column=8).value or '',
                        'created_date': sheet.cell(row=row, column=9).value or '',
                        'last_modified': sheet.cell(row=row, column=10).value or '',
                        'file_path': sheet.cell(row=row, column=11).value or ''
                    }
                    projects.append(project_data)
            
            workbook.close()
            return projects
            
        except Exception as e:
            print(f"Error listing projects: {e}")
            return []
    
    def load_project(self, project_id: str) -> Optional[SurveyProject]:
        """Load a project by ID from Excel file."""
        import openpyxl
        from compsurvey_calculations import Point, TraverseSegment, PlacingPoint, RayTraceResults
        
        # Find project in index
        projects = self.list_projects()
        project_info_data = None
        
        for project_data in projects:
            if project_data['project_id'] == project_id:
                project_info_data = project_data
                break
        
        if not project_info_data:
            return None
        
        # Load project file
        project_file_path = self.projects_directory / project_info_data['file_path']
        if not project_file_path.exists():
            return None
        
        try:
            workbook = openpyxl.load_workbook(project_file_path)
            
            # Load project info
            project_info = ProjectInfo.from_dict(project_info_data)
            project = SurveyProject(info=project_info)
            
            # Load known points
            if 'Known_Points' in workbook.sheetnames:
                points_sheet = workbook['Known_Points']
                for row in range(2, points_sheet.max_row + 1):
                    if points_sheet.cell(row=row, column=1).value:
                        point = Point(
                            name=points_sheet.cell(row=row, column=1).value,
                            northing=float(points_sheet.cell(row=row, column=2).value or 0),
                            easting=float(points_sheet.cell(row=row, column=3).value or 0),
                            point_type=points_sheet.cell(row=row, column=4).value or 'I.P New',
                            description=points_sheet.cell(row=row, column=5).value or ''
                        )
                        project.known_points.append(point)
            
            # Load traverse segments
            if 'Traverse_Segments' in workbook.sheetnames:
                traverse_sheet = workbook['Traverse_Segments']
                for row in range(2, traverse_sheet.max_row + 1):
                    if traverse_sheet.cell(row=row, column=1).value:
                        segment = TraverseSegment(
                            from_point=traverse_sheet.cell(row=row, column=1).value,
                            to_point=traverse_sheet.cell(row=row, column=2).value,
                            bearing_deg=int(traverse_sheet.cell(row=row, column=3).value or 0),
                            bearing_min=int(traverse_sheet.cell(row=row, column=4).value or 0),
                            bearing_sec=float(traverse_sheet.cell(row=row, column=5).value or 0),
                            distance=float(traverse_sheet.cell(row=row, column=6).value or 0)
                        )
                        project.traverse_segments.append(segment)
            
            # Load placing points
            if 'Placing_Points' in workbook.sheetnames:
                placing_sheet = workbook['Placing_Points']
                for row in range(2, placing_sheet.max_row + 1):
                    if placing_sheet.cell(row=row, column=1).value:
                        placing_point = PlacingPoint(
                            name=placing_sheet.cell(row=row, column=1).value,
                            northing=float(placing_sheet.cell(row=row, column=2).value or 0),
                            easting=float(placing_sheet.cell(row=row, column=3).value or 0),
                            point_type=placing_sheet.cell(row=row, column=4).value or 'Boundary',
                            description=placing_sheet.cell(row=row, column=5).value or ''
                        )
                        project.placing_points.append(placing_point)

            # Load placing pairs
            if 'Placing_Pairs' in workbook.sheetnames:
                pairs_sheet = workbook['Placing_Pairs']
                placing_pairs = []
                for row in range(2, pairs_sheet.max_row + 1):
                    from_point = pairs_sheet.cell(row=row, column=1).value
                    to_point = pairs_sheet.cell(row=row, column=2).value
                    if from_point and to_point:
                        placing_pairs.append({
                            'from_point': from_point,
                            'to_point': to_point
                        })
                project.placing_pairs = placing_pairs
            
            # Load boundary points
            if 'Boundary_Points' in workbook.sheetnames:
                boundary_sheet = workbook['Boundary_Points']
                boundary_points = []
                for row in range(2, boundary_sheet.max_row + 1):
                    if boundary_sheet.cell(row=row, column=2).value:
                        boundary_points.append(boundary_sheet.cell(row=row, column=2).value)
                project.boundary_points = boundary_points
            
            workbook.close()
            return project
            
        except Exception as e:
            print(f"Error loading project: {e}")
            return None
    
    def delete_project(self, project_id: str) -> bool:
        """Delete a project and its associated files."""
        import openpyxl
        
        # Find project in index
        projects = self.list_projects()
        project_to_delete = None
        
        for project_data in projects:
            if project_data['project_id'] == project_id:
                project_to_delete = project_data
                break
        
        if not project_to_delete:
            return False
        
        try:
            # Delete project file
            project_file_path = self.projects_directory / project_to_delete['file_path']
            if project_file_path.exists():
                project_file_path.unlink()
            
            # Remove from index
            workbook = openpyxl.load_workbook(self.projects_index_file)
            sheet = workbook.active
            
            # Find and remove row
            for row in range(2, sheet.max_row + 1):
                if sheet.cell(row=row, column=1).value == project_id:
                    sheet.delete_rows(row)
                    break
            
            workbook.save(self.projects_index_file)
            workbook.close()
            return True
            
        except Exception as e:
            print(f"Error deleting project: {e}")
            return False


# Example usage
if __name__ == "__main__":
    # Test project creation and management
    manager = ProjectManager()
    
    # Create a test project
    project = manager.create_project(
        name="Test Survey Project",
        lr_number="123/456",
        surveyor_name="John Doe",
        locality="Nairobi",
        authority="Ministry of Lands",
        requirement="Lease renewal survey"
    )
    
    print(f"Created project: {project.info.name} (ID: {project.info.project_id})")
    
    # List projects
    projects = manager.list_projects()
    print(f"Total projects: {len(projects)}")
    
    # Load project
    loaded_project = manager.load_project(project.info.project_id)
    if loaded_project:
        print(f"Loaded project: {loaded_project.info.name}")
    else:
        print("Failed to load project")
