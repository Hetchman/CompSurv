"""
CompSurv - Survey Compilation Tool
Streamlit Web Application for Kenyan Survey Standards with Project Management
"""

import streamlit as st
import pandas as pd
import json
import math
from typing import Dict, List
from datetime import datetime
from pathlib import Path
from compsurvey_calculations import (
    SurveyCalculator, Point, TraverseSegment, RayTraceResults, PlacingPoint
)
from excel_generator import ExcelGenerator
from project_models import ProjectManager, SurveyProject, ProjectInfo

# Page configuration
st.set_page_config(
    page_title="CompSurv - Survey Compilation Tool",
    page_icon="📐",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Custom CSS for better styling
st.markdown("""
<style>
.main-header {
    font-size: 2.5rem;
    color: #1e3a8a;
    text-align: center;
    margin-bottom: 2rem;
}
.section-header {
    font-size: 1.5rem;
    color: #2563eb;
    border-bottom: 2px solid #3b82f6;
    padding-bottom: 0.5rem;
    margin: 1.5rem 0 1rem 0;
}
.metric-container {
    background-color: #f8fafc;
    padding: 1rem;
    border-radius: 0.5rem;
    border: 1px solid #e2e8f0;
    margin: 0.5rem 0;
}
.error-message {
    background-color: #fef2f2;
    color: #dc2626;
    padding: 1rem;
    border-radius: 0.5rem;
    border: 1px solid #fecaca;
    margin: 1rem 0;
}
.success-message {
    background-color: #f0fdf4;
    color: #166534;
    padding: 1rem;
    border-radius: 0.5rem;
    border: 1px solid #bbf7d0;
    margin: 1rem 0;
}
</style>
""", unsafe_allow_html=True)

# Initialize session state
def init_session_state():
    """Initialize session state variables"""
    if 'project_manager' not in st.session_state:
        st.session_state.project_manager = ProjectManager()
    if 'current_project' not in st.session_state:
        st.session_state.current_project = None
    if 'calculator' not in st.session_state:
        st.session_state.calculator = SurveyCalculator()
    if 'known_points' not in st.session_state:
        st.session_state.known_points = []
    if 'traverse_segments' not in st.session_state:
        st.session_state.traverse_segments = []
    if 'boundary_points' not in st.session_state:
        st.session_state.boundary_points = []
    if 'placing_points' not in st.session_state:
        st.session_state.placing_points = []
    if 'placing_pairs' not in st.session_state:
        st.session_state.placing_pairs = []
    if 'project_details' not in st.session_state:
        st.session_state.project_details = {
            'project_name': '',
            'surveyor_name': '',
            'date': '',
            'lr_number': ''
        }

def format_dms_display(deg: float, min: float, sec: float) -> str:
    """Format DMS for display"""
    sign = "-" if deg < 0 else ""
    return f"{sign}{abs(int(deg))}° {int(min)}' {sec:.2f}\""

def show_project_management_sidebar():
    """Show project management controls in sidebar"""
    st.sidebar.subheader("📁 Project Management")
    
    # Current project display
    if st.session_state.current_project:
        st.sidebar.success(f"**Current Project:**\n{st.session_state.current_project.info.name}")
        
        # Project actions
        col1, col2 = st.sidebar.columns(2)
        
        with col1:
            if st.sidebar.button("💾 Save", use_container_width=True):
                try:
                    # Update project data from session state
                    if hasattr(st.session_state, 'current_project') and st.session_state.current_project:
                        sync_session_to_project()
                        st.session_state.project_manager.save_project(st.session_state.current_project)
                        st.sidebar.success("Project saved!")
                except Exception as e:
                    st.sidebar.error(f"Save failed: {str(e)}")
        
        with col2:
            if st.sidebar.button("📂 Load", use_container_width=True):
                # Clear session and show load dialog
                st.session_state.show_load_dialog = True
    else:
        st.sidebar.info("No project loaded")
    
    # Project operations
    with st.sidebar.expander("➕ New Project", expanded=st.session_state.current_project is None):
        with st.form("new_project_form"):
            project_name = st.text_input("Project Name*", placeholder="e.g., Lease Renewal Survey")
            lr_number = st.text_input("L.R. Number", placeholder="e.g., 209/1865")
            surveyor_name = st.text_input("Surveyor Name", placeholder="Licensed Surveyor")
            locality = st.text_input("Locality", placeholder="e.g., Nairobi")
            authority = st.text_input("Authority", placeholder="e.g., Ministry of Lands")
            requirement = st.text_input("Requirement", placeholder="e.g., Lease renewal")
            
            if st.form_submit_button("Create Project", type="primary"):
                if project_name.strip():
                    try:
                        # Create new project
                        new_project = st.session_state.project_manager.create_project(
                            name=project_name,
                            lr_number=lr_number,
                            surveyor_name=surveyor_name,
                            locality=locality,
                            authority=authority,
                            requirement=requirement
                        )
                        
                        # Set as current project and sync to session
                        st.session_state.current_project = new_project
                        sync_project_to_session(new_project)
                        
                        st.sidebar.success(f"Project '{project_name}' created!")
                        st.rerun()
                        
                    except Exception as e:
                        st.sidebar.error(f"Error creating project: {str(e)}")
                else:
                    st.sidebar.error("Project name is required")
    
    # Load existing project
    with st.sidebar.expander("📂 Load Project"):
        projects = st.session_state.project_manager.list_projects()
        
        if projects:
            project_options = ["Select a project..."] + [f"{p['name']} ({p['lr_number']})" for p in projects]
            
            selected_index = st.selectbox(
                "Available Projects:",
                range(len(project_options)),
                format_func=lambda x: project_options[x],
                key="project_selector"
            )
            
            if selected_index > 0:
                selected_project_data = projects[selected_index - 1]
                
                if st.button("Load Selected Project", type="secondary"):
                    try:
                        # Load project
                        loaded_project = st.session_state.project_manager.load_project(
                            selected_project_data['project_id']
                        )
                        
                        if loaded_project:
                            st.session_state.current_project = loaded_project
                            sync_project_to_session(loaded_project)
                            st.sidebar.success(f"Loaded: {loaded_project.info.name}")
                            st.rerun()
                        else:
                            st.sidebar.error("Failed to load project")
                            
                    except Exception as e:
                        st.sidebar.error(f"Error loading project: {str(e)}")
        else:
            st.sidebar.info("No saved projects found")

def sync_project_to_session(project: SurveyProject):
    """Sync project data to session state"""
    # Update project details
    st.session_state.project_details = {
        'project_name': project.info.name,
        'surveyor_name': project.info.surveyor_name,
        'date': project.info.created_date.strftime('%Y-%m-%d'),
        'lr_number': project.info.lr_number
    }
    
    # Update points and segments
    st.session_state.known_points = project.known_points.copy()
    st.session_state.traverse_segments = project.traverse_segments.copy()
    st.session_state.placing_points = project.placing_points.copy()
    st.session_state.placing_pairs = project.placing_pairs.copy()
    st.session_state.boundary_points = project.boundary_points.copy()
    
    # Update calculator
    st.session_state.calculator = SurveyCalculator()
    for point in st.session_state.known_points:
        st.session_state.calculator.add_known_point(point)
    for segment in st.session_state.traverse_segments:
        st.session_state.calculator.add_traverse_segment(segment)
    for placing in st.session_state.placing_points:
        st.session_state.calculator.add_placing_point(placing)
    st.session_state.calculator.set_boundary_points(st.session_state.boundary_points)

def sync_session_to_project():
    """Sync session state data to current project"""
    if not st.session_state.current_project:
        return
    
    # Update project info
    project = st.session_state.current_project
    project.info.name = st.session_state.project_details.get('project_name', project.info.name)
    project.info.surveyor_name = st.session_state.project_details.get('surveyor_name', project.info.surveyor_name)
    project.info.lr_number = st.session_state.project_details.get('lr_number', project.info.lr_number)
    
    # Update project data
    project.known_points = st.session_state.known_points.copy()
    project.traverse_segments = st.session_state.traverse_segments.copy()
    project.placing_points = st.session_state.placing_points.copy()
    project.placing_pairs = st.session_state.placing_pairs.copy()
    project.boundary_points = st.session_state.boundary_points.copy()
    
    # Update last modified time
    project.info.last_modified = datetime.now()

def main():
    """Main application"""
    init_session_state()
    
    # Main header
    st.markdown('<h1 class="main-header">📐 CompSurv</h1>', unsafe_allow_html=True)
    st.markdown('<p style="text-align: center; color: #64748b; font-size: 1.1rem;">Survey Compilation Tool for Kenyan Standards</p>', unsafe_allow_html=True)
    
    # Sidebar navigation
    st.sidebar.title("Navigation")
    
    # Project management section
    show_project_management_sidebar()
    
    st.sidebar.markdown("---")
    
    page = st.sidebar.selectbox(
        "Select Section",
        ["Project Details", "Control Points", "Traverse Data", "Placing Points", "Boundary Definition", "Ray-Trace Results", "Export"]
    )
    
    # Progress indicator
    progress_steps = ["Project Details", "Control Points", "Traverse Data", "Placing Points", "Boundary Definition", "Ray-Trace Results", "Export"]
    current_step = progress_steps.index(page)
    progress = (current_step + 1) / len(progress_steps)
    st.sidebar.progress(progress)
    st.sidebar.write(f"Step {current_step + 1} of {len(progress_steps)}")
    
    # Page content based on selection
    if page == "Project Details":
        show_project_details()
    elif page == "Control Points":
        show_control_points()
    elif page == "Traverse Data":
        show_traverse_data()
    elif page == "Placing Points":
        show_placing_points()
    elif page == "Boundary Definition":
        show_boundary_definition()
    elif page == "Ray-Trace Results":
        show_ray_trace_results()
    elif page == "Export":
        show_export_options()
    
    # Footer
    st.markdown("---")
    st.markdown(
        '<p style="text-align: center; color: #64748b;">CompSurv - Professional Survey Compilation Tool</p>',
        unsafe_allow_html=True
    )

def show_project_details():
    """Project details input section"""
    st.markdown('<h2 class="section-header">Project Details</h2>', unsafe_allow_html=True)
    
    if st.session_state.current_project:
        st.success(f"🎯 **Current Project:** {st.session_state.current_project.info.name}")
        
        # Show project status
        counts = st.session_state.current_project.get_point_count()
        col1, col2, col3, col4 = st.columns(4)
        
        with col1:
            st.metric("Control Points", counts['known_points'])
        with col2:
            st.metric("Traverse Segments", counts['traverse_segments'])
        with col3:
            st.metric("Placing Points", counts['placing_points'])
        with col4:
            st.metric("Boundary Points", counts['boundary_points'])
        
        # Project readiness indicators
        st.markdown("### Project Status")
        
        ready_for_calc = st.session_state.current_project.is_ready_for_calculation()
        ready_for_area = st.session_state.current_project.is_ready_for_area_calculation()
        
        if ready_for_calc:
            st.success("✅ Ready for ray-trace calculations")
        else:
            st.warning("⚠️ Need at least 2 control points and 1 traverse segment for calculations")
        
        if ready_for_area:
            st.success("✅ Ready for area calculations")
        else:
            st.warning("⚠️ Need at least 3 boundary points for area calculations")
    
    else:
        st.warning("⚠️ No project loaded. Please create or load a project from the sidebar.")
        
        # Show quick start guide
        st.markdown("### Quick Start Guide")
        st.markdown("""
        1. ➕ **Create a new project** using the sidebar form
        2. 📂 **Or load an existing project** from the sidebar
        3. 📍 **Add control points** with known coordinates
        4. 📏 **Define traverse segments** between points
        5. 📍 **Add placing points** from existing survey plans
        6. 🗓️ **Define boundary** for area calculation
        7. 🧮 **Calculate ray-trace** adjustments
        8. 📄 **Export Excel** compilation document
        """)
    
    # Editable project details (if project exists)
    if st.session_state.current_project:
        st.markdown("---")
        st.markdown("### Edit Project Details")
        
        with st.expander("✏️ Edit Project Information"):
            col1, col2 = st.columns(2)
            
            with col1:
                new_name = st.text_input(
                    "Project Name", 
                    value=st.session_state.current_project.info.name,
                    key="edit_project_name"
                )
                
                new_lr_number = st.text_input(
                    "L.R. Number", 
                    value=st.session_state.current_project.info.lr_number,
                    key="edit_lr_number"
                )
                
                new_locality = st.text_input(
                    "Locality", 
                    value=st.session_state.current_project.info.locality,
                    key="edit_locality"
                )
            
            with col2:
                new_surveyor = st.text_input(
                    "Surveyor Name", 
                    value=st.session_state.current_project.info.surveyor_name,
                    key="edit_surveyor"
                )
                
                new_authority = st.text_input(
                    "Authority", 
                    value=st.session_state.current_project.info.authority,
                    key="edit_authority"
                )
                
                new_requirement = st.text_input(
                    "Requirement", 
                    value=st.session_state.current_project.info.requirement,
                    key="edit_requirement"
                )
            
            if st.button("Update Project Details", type="secondary"):
                # Update project info
                st.session_state.current_project.info.name = new_name
                st.session_state.current_project.info.lr_number = new_lr_number
                st.session_state.current_project.info.locality = new_locality
                st.session_state.current_project.info.surveyor_name = new_surveyor
                st.session_state.current_project.info.authority = new_authority
                st.session_state.current_project.info.requirement = new_requirement
                st.session_state.current_project.info.last_modified = datetime.now()
                
                # Update session state for compatibility
                st.session_state.project_details['project_name'] = new_name
                st.session_state.project_details['lr_number'] = new_lr_number
                st.session_state.project_details['surveyor_name'] = new_surveyor
                
                st.success("✅ Project details updated!")
                st.rerun()

def show_control_points():
    """Control points input section"""
    st.markdown('<h2 class="section-header">Control Points</h2>', unsafe_allow_html=True)
    
    if not st.session_state.current_project:
        st.warning("⚠️ Please create or load a project first.")
        return
    
    st.info("📍 Enter at least 2 control points with known coordinates for ray-trace adjustment.")
    
    # Add new control point form
    with st.expander("➕ Add New Control Point", expanded=len(st.session_state.known_points) < 2):
        col1, col2, col3 = st.columns(3)
        
        with col1:
            point_name = st.text_input("Point Name", placeholder="e.g., 1865S")
            point_type = st.selectbox("Point Type", [
                "I.P.C Old", "I.P. Old", "I.P New", "Beacon", "Peg", "Other"
            ])
        
        with col2:
            northing = st.number_input("Northing (m)", format="%.3f", step=0.001)
            description = st.text_input("Description", placeholder="e.g., F/R No. 172/127")
        
        with col3:
            easting = st.number_input("Easting (m)", format="%.3f", step=0.001)
            
        if st.button("Add Control Point", use_container_width=True):
            if point_name and northing != 0.0 and easting != 0.0:
                try:
                    new_point = Point(point_name, northing, easting, point_type, description)
                    st.session_state.known_points.append(new_point)
                    st.session_state.calculator.add_known_point(new_point)
                    
                    # Update current project if exists
                    if st.session_state.current_project:
                        st.session_state.current_project.add_known_point(new_point)
                    
                    st.success(f"✅ Added control point: {point_name}")
                    st.rerun()
                except ValueError as e:
                    st.error(f"❌ Error adding point: {str(e)}")
            else:
                st.error("❌ Please fill in all required fields")
    
    # Display existing control points
    if st.session_state.known_points:
        st.markdown("### Current Control Points")
        
        # Create DataFrame for display
        points_data = []
        for i, point in enumerate(st.session_state.known_points):
            points_data.append({
                "Point Name": point.name,
                "Northing": f"{point.northing:.3f}",
                "Easting": f"{point.easting:.3f}",
                "Type": point.point_type,
                "Description": point.description
            })
        
        df = pd.DataFrame(points_data)
        st.dataframe(df, use_container_width=True)
        
        # Delete point option
        if len(st.session_state.known_points) > 0:
            col1, col2 = st.columns([3, 1])
            with col1:
                point_to_delete = st.selectbox(
                    "Select point to delete:",
                    options=[p.name for p in st.session_state.known_points]
                )
            with col2:
                if st.button("🗑️ Delete", use_container_width=True):
                    st.session_state.known_points = [
                        p for p in st.session_state.known_points if p.name != point_to_delete
                    ]
                    # Rebuild calculator
                    st.session_state.calculator = SurveyCalculator()
                    for point in st.session_state.known_points:
                        st.session_state.calculator.add_known_point(point)
                    st.success(f"Deleted point: {point_to_delete}")
                    st.rerun()
    
    # Status check
    num_points = len(st.session_state.known_points)
    if num_points < 2:
        st.warning(f"⚠️ Need at least 2 control points. Currently have {num_points}.")
    else:
        st.success(f"✅ {num_points} control points added. Ready for traverse data.")

def show_traverse_data():
    """Traverse data input section"""
    st.markdown('<h2 class="section-header">Traverse Network</h2>', unsafe_allow_html=True)
    
    if not st.session_state.current_project:
        st.warning("⚠️ Please create or load a project first.")
        return
    
    if len(st.session_state.known_points) < 2:
        st.warning("⚠️ Please add at least 2 control points before entering traverse data.")
        return
    
    st.info("🔗 Enter traverse segments connecting your control points. Each segment requires a bearing (degrees, minutes, seconds) and distance.")
    
    # Add new traverse segment form
    with st.expander("➕ Add New Traverse Segment", expanded=len(st.session_state.traverse_segments) == 0):
        col1, col2 = st.columns(2)
        
        # Get all available point names (known points + points in existing segments)
        all_points = set([p.name for p in st.session_state.known_points])
        for seg in st.session_state.traverse_segments:
            all_points.add(seg.from_point)
            all_points.add(seg.to_point)
        all_points = sorted(list(all_points))
        
        with col1:
            from_point = st.selectbox("From Point", options=all_points, key="from_point")
            to_point = st.text_input("To Point", placeholder="e.g., Bn1", key="to_point")
        
        with col2:
            distance = st.number_input("Distance (m)", min_value=0.001, format="%.3f", step=0.001, key="distance")
        
        # Bearing input
        st.markdown("**Bearing (Degrees, Minutes, Seconds):**")
        bearing_col1, bearing_col2, bearing_col3 = st.columns(3)
        
        with bearing_col1:
            bearing_deg = st.number_input("Degrees", min_value=0, max_value=359, step=1, key="bearing_deg")
        with bearing_col2:
            bearing_min = st.number_input("Minutes", min_value=0, max_value=59, step=1, key="bearing_min")
        with bearing_col3:
            bearing_sec = st.number_input("Seconds", min_value=0.0, max_value=59.99, format="%.2f", step=0.01, key="bearing_sec")
        
        if st.button("Add Traverse Segment", use_container_width=True):
            if from_point and to_point and distance > 0:
                new_segment = TraverseSegment(
                    from_point, to_point, bearing_deg, bearing_min, bearing_sec, distance
                )
                st.session_state.traverse_segments.append(new_segment)
                st.session_state.calculator.add_traverse_segment(new_segment)
                
                # Update current project if exists
                if st.session_state.current_project:
                    st.session_state.current_project.add_traverse_segment(new_segment)
                
                st.success(f"✅ Added traverse segment: {from_point} → {to_point}")
                st.rerun()
            else:
                st.error("Please fill in all required fields")
    
    # Display existing traverse segments
    if st.session_state.traverse_segments:
        st.markdown("### Current Traverse Network")
        
        # Create DataFrame for display
        segments_data = []
        for i, seg in enumerate(st.session_state.traverse_segments):
            bearing_display = format_dms_display(seg.bearing_deg, seg.bearing_min, seg.bearing_sec)
            segments_data.append({
                "From": seg.from_point,
                "To": seg.to_point,
                "Bearing": bearing_display,
                "Distance (m)": f"{seg.distance:.3f}"
            })
        
        df = pd.DataFrame(segments_data)
        st.dataframe(df, use_container_width=True)
        
        # Delete segment option
        if len(st.session_state.traverse_segments) > 0:
            col1, col2 = st.columns([3, 1])
            with col1:
                segment_to_delete = st.selectbox(
                    "Select segment to delete:",
                    options=[f"{seg.from_point} → {seg.to_point}" for seg in st.session_state.traverse_segments]
                )
            with col2:
                if st.button("🗑️ Delete", use_container_width=True, key="delete_segment"):
                    index_to_delete = next(i for i, seg in enumerate(st.session_state.traverse_segments) 
                                         if f"{seg.from_point} → {seg.to_point}" == segment_to_delete)
                    st.session_state.traverse_segments.pop(index_to_delete)
                    
                    # Rebuild calculator
                    st.session_state.calculator = SurveyCalculator()
                    for point in st.session_state.known_points:
                        st.session_state.calculator.add_known_point(point)
                    for seg in st.session_state.traverse_segments:
                        st.session_state.calculator.add_traverse_segment(seg)
                    
                    st.success(f"Deleted segment: {segment_to_delete}")
                    st.rerun()
    
    # Status check
    num_segments = len(st.session_state.traverse_segments)
    if num_segments == 0:
        st.warning("⚠️ No traverse segments added yet.")
    else:
        st.success(f"✅ {num_segments} traverse segments added.")

def show_placing_points():
    """Placing points (boundary points from existing survey) input section"""
    st.markdown('<h2 class="section-header">Placing Points</h2>', unsafe_allow_html=True)
    
    st.info("🎯 Enter boundary/placing points from existing survey plans (Folio Registry). These are points like Tr1, Tr2, K2a, K2b, K1 that need to be located in the field.")
    
    # Add new placing point form
    with st.expander("➕ Add New Placing Point", expanded=len(st.session_state.placing_points) == 0):
        col1, col2, col3 = st.columns(3)
        
        with col1:
            point_name = st.text_input("Point Name", placeholder="e.g., Tr1", key="placing_name")
            point_type = st.selectbox("Point Type", [
                "Boundary", "Corner", "Traverse", "Reference", "Other"
            ], key="placing_type")
        
        with col2:
            northing = st.number_input("Northing (m)", format="%.3f", step=0.001, key="placing_north")
            description = st.text_input("Description", placeholder="e.g., From F/R plan", key="placing_desc")
        
        with col3:
            easting = st.number_input("Easting (m)", format="%.3f", step=0.001, key="placing_east")
            
        if st.button("Add Placing Point", use_container_width=True, key="add_placing"):
            if point_name and northing != 0.0 and easting != 0.0:
                new_placing_point = PlacingPoint(point_name, northing, easting, point_type, description)
                st.session_state.placing_points.append(new_placing_point)
                st.session_state.calculator.add_placing_point(new_placing_point)
                
                # Update current project if exists
                if st.session_state.current_project:
                    st.session_state.current_project.add_placing_point(new_placing_point)
                
                st.success(f"✅ Added placing point: {point_name}")
                st.rerun()
            else:
                st.error("Please fill in all required fields")
    
    # Display existing placing points
    if st.session_state.placing_points:
        st.markdown("### Current Placing Points")
        
        # Create DataFrame for display
        placing_data = []
        for i, point in enumerate(st.session_state.placing_points):
            placing_data.append({
                "Point Name": point.name,
                "Northing": f"{point.northing:.3f}",
                "Easting": f"{point.easting:.3f}",
                "Type": point.point_type,
                "Description": point.description
            })
        
        df = pd.DataFrame(placing_data)
        st.dataframe(df, use_container_width=True)
        
        # Delete point option
        if len(st.session_state.placing_points) > 0:
            col1, col2 = st.columns([3, 1])
            with col1:
                point_to_delete = st.selectbox(
                    "Select placing point to delete:",
                    options=[p.name for p in st.session_state.placing_points],
                    key="delete_placing_select"
                )
            with col2:
                if st.button("🗑️ Delete", use_container_width=True, key="delete_placing"):
                    st.session_state.placing_points = [
                        p for p in st.session_state.placing_points if p.name != point_to_delete
                    ]
                    # Rebuild calculator
                    st.session_state.calculator = SurveyCalculator()
                    for point in st.session_state.known_points:
                        st.session_state.calculator.add_known_point(point)
                    for seg in st.session_state.traverse_segments:
                        st.session_state.calculator.add_traverse_segment(seg)
                    for placing in st.session_state.placing_points:
                        st.session_state.calculator.add_placing_point(placing)
                    # Remove any placing pairs that reference deleted points
                    valid_placing_names = {p.name for p in st.session_state.placing_points}
                    st.session_state.placing_pairs = [
                        pair for pair in st.session_state.placing_pairs
                        if pair.get('to_point') in valid_placing_names
                    ]
                    st.success(f"Deleted placing point: {point_to_delete}")
                    st.rerun()
    
    # Status check
    num_placing = len(st.session_state.placing_points)
    if num_placing == 0:
        st.warning("⚠️ No placing points added yet. Add boundary points from your survey plan.")
    else:
        st.success(f"✅ {num_placing} placing points added.")

    # Placing data pair mapping UI
    st.markdown("### Placing Data Pair Mapping")
    st.info("Map base points (control/traverse) to placing points for the Placing Data sheet.")

    base_points = {p.name for p in st.session_state.known_points}
    for seg in st.session_state.traverse_segments:
        base_points.add(seg.from_point)
        base_points.add(seg.to_point)
    base_points = sorted(base_points)
    placing_names = sorted([p.name for p in st.session_state.placing_points])

    # Clean up invalid pairs
    st.session_state.placing_pairs = [
        pair for pair in st.session_state.placing_pairs
        if pair.get('from_point') in base_points and pair.get('to_point') in placing_names
    ]

    if not base_points or not placing_names:
        st.warning("Add control/traverse points and placing points to create pair mappings.")
        return

    with st.expander("➕ Add Pair", expanded=len(st.session_state.placing_pairs) == 0):
        col1, col2, col3 = st.columns([3, 3, 1])
        with col1:
            from_point = st.selectbox(
                "Base Point",
                options=base_points,
                key="placing_pair_from"
            )
        with col2:
            to_point = st.selectbox(
                "Placing Point",
                options=placing_names,
                key="placing_pair_to"
            )
        with col3:
            if st.button("Add", use_container_width=True, key="add_placing_pair"):
                st.session_state.placing_pairs.append({
                    'from_point': from_point,
                    'to_point': to_point
                })
                if st.session_state.current_project:
                    st.session_state.current_project.set_placing_pairs(st.session_state.placing_pairs)
                st.success(f"Added pair: {from_point} -> {to_point}")
                st.rerun()

    if st.session_state.placing_pairs:
        st.markdown("#### Current Pairs")
        pairs_df = pd.DataFrame([
            {"Base Point": pair.get('from_point', ''), "Placing Point": pair.get('to_point', '')}
            for pair in st.session_state.placing_pairs
        ])
        st.dataframe(pairs_df, use_container_width=True)

        col1, col2 = st.columns([3, 1])
        with col1:
            pair_labels = [
                f"{pair.get('from_point', '')} -> {pair.get('to_point', '')}"
                for pair in st.session_state.placing_pairs
            ]
            pair_to_delete = st.selectbox(
                "Select pair to delete:",
                options=pair_labels,
                key="delete_pair_select"
            )
        with col2:
            if st.button("🗑️ Delete", use_container_width=True, key="delete_pair_button"):
                delete_index = pair_labels.index(pair_to_delete)
                st.session_state.placing_pairs.pop(delete_index)
                if st.session_state.current_project:
                    st.session_state.current_project.set_placing_pairs(st.session_state.placing_pairs)
                st.success("Deleted placing pair.")
                st.rerun()


def show_boundary_definition():
    """Boundary definition section"""
    st.markdown('<h2 class="section-header">Boundary Definition</h2>', unsafe_allow_html=True)
    
    st.info("🏠 Define the boundary points in sequence for area calculation. Include both control points and placing points.")
    
    # Get all available points (control + traverse + placing)
    all_points = set([p.name for p in st.session_state.known_points])
    for seg in st.session_state.traverse_segments:
        all_points.add(seg.from_point)
        all_points.add(seg.to_point)
    for placing in st.session_state.placing_points:
        all_points.add(placing.name)
    all_points = sorted(list(all_points))
    
    if not all_points:
        st.warning("No points available. Please add control points, traverse data, and placing points first.")
        return
    
    st.markdown("**Select boundary points in sequence:**")
    selected_points = st.multiselect(
        "Boundary Points (in order):",
        options=all_points,
        default=st.session_state.boundary_points if st.session_state.boundary_points else [],
        help="Select points that form the boundary of your survey area. Order matters for area calculation."
    )
    
    if selected_points != st.session_state.boundary_points:
        st.session_state.boundary_points = selected_points
        st.session_state.calculator.set_boundary_points(selected_points)
    
    # Display current boundary
    if st.session_state.boundary_points:
        st.markdown("### Current Boundary")
        boundary_df = pd.DataFrame({
            "Sequence": range(1, len(st.session_state.boundary_points) + 1),
            "Point Name": st.session_state.boundary_points
        })
        st.dataframe(boundary_df, use_container_width=True)
        
        if len(st.session_state.boundary_points) >= 3:
            st.success(f"✅ Boundary defined with {len(st.session_state.boundary_points)} points.")
        else:
            st.warning("⚠️ Need at least 3 points to define a boundary.")
    else:
        st.warning("⚠️ No boundary points selected.")

def show_ray_trace_results():
    """Ray-trace results and calculations"""
    st.markdown('<h2 class="section-header">Ray-Trace Results</h2>', unsafe_allow_html=True)
    
    # Check if we have enough data
    if len(st.session_state.known_points) < 2:
        st.warning("⚠️ Need at least 2 control points for ray-trace calculations.")
        return
    
    if len(st.session_state.traverse_segments) == 0:
        st.warning("⚠️ Need traverse segments for ray-trace calculations.")
        return
    
    try:
        # Calculate ray-trace adjustment
        with st.spinner("Calculating ray-trace adjustment..."):
            results = st.session_state.calculator.calculate_ray_trace_adjustment()
        
        # Display results
        col1, col2 = st.columns(2)
        
        with col1:
            st.markdown("### Ray-Trace Adjustment Parameters")
            
            # Bearing swing
            bearing_swing_sign = "-" if any([results.bearing_swing_deg < 0, results.bearing_swing_min < 0, results.bearing_swing_sec < 0]) else ""
            bearing_swing_display = f"{bearing_swing_sign}{abs(results.bearing_swing_deg)}° {abs(results.bearing_swing_min)}' {abs(results.bearing_swing_sec):.2f}\""
            
            st.metric("Bearing Swing", bearing_swing_display)
            st.metric("Scale Factor", f"{results.scale_factor:.8f}")
            
        with col2:
            st.markdown("### Misclosure")
            
            misclosure_magnitude = math.sqrt(results.misclosure_north**2 + results.misclosure_east**2)
            
            st.metric("Misclosure North", f"{results.misclosure_north:.3f} m")
            st.metric("Misclosure East", f"{results.misclosure_east:.3f} m")
            st.metric("Total Misclosure", f"{misclosure_magnitude:.3f} m")
        
        # Coordinates display
        st.markdown("### Final Coordinates")
        
        coords_data = []
        for name, point in results.final_coordinates.items():
            coords_data.append({
                "Point Name": name,
                "Northing": f"{point.northing:.3f}",
                "Easting": f"{point.easting:.3f}",
                "Type": point.point_type
            })
        
        coords_df = pd.DataFrame(coords_data)
        st.dataframe(coords_df, use_container_width=True)
        
        # Area calculation if boundary is defined
        if len(st.session_state.boundary_points) >= 3:
            st.markdown("### Area Calculation")
            
            try:
                # Use all coordinates (control + traverse + placing points)
                all_coordinates = st.session_state.calculator.get_all_coordinates()
                area_m2 = st.session_state.calculator.calculate_area(
                    all_coordinates, 
                    st.session_state.boundary_points
                )
                area_ha = area_m2 / 10000
                
                col1, col2 = st.columns(2)
                with col1:
                    st.metric("Area (m²)", f"{area_m2:.4f}")
                with col2:
                    st.metric("Area (Ha)", f"{area_ha:.4f}")
                
                # Show boundary points coordinates
                with st.expander("📋 Boundary Points Details"):
                    boundary_coords = []
                    for point_name in st.session_state.boundary_points:
                        if point_name in all_coordinates:
                            point = all_coordinates[point_name]
                            boundary_coords.append({
                                "Point": point.name,
                                "Northing": f"{point.northing:.3f}",
                                "Easting": f"{point.easting:.3f}",
                                "Type": point.point_type
                            })
                    
                    if boundary_coords:
                        boundary_df = pd.DataFrame(boundary_coords)
                        st.dataframe(boundary_df, use_container_width=True)
                
            except Exception as e:
                st.error(f"Error calculating area: {str(e)}")
        
        # Quality assessment
        st.markdown("### Quality Assessment")
        
        # Check misclosure tolerance (example: 1:5000 for urban surveys)
        total_distance = sum(seg.distance for seg in st.session_state.traverse_segments)
        tolerance = total_distance / 5000  # 1:5000 tolerance
        
        if misclosure_magnitude <= tolerance:
            st.success(f"✅ Misclosure ({misclosure_magnitude:.3f}m) is within acceptable tolerance ({tolerance:.3f}m)")
        else:
            st.warning(f"⚠️ Misclosure ({misclosure_magnitude:.3f}m) exceeds recommended tolerance ({tolerance:.3f}m)")
        
    except Exception as e:
        st.error(f"❌ Error in ray-trace calculations: {str(e)}")
        
        # Provide specific guidance based on the error
        if "No valid end point found" in str(e):
            st.info(
                "**Traverse Network Setup:**\n\n"
                "• Ensure your traverse connects your control points\n"
                "• Example: If you have control points A and B, your traverse should be:\n"
                "  - A → Bn1 → Bn2 → ... → B (connecting A to B)\n"
                "• Or include a segment that ends at one of your control points\n\n"
                "**Check your traverse data:**\n"
                "• Verify 'From Point' and 'To Point' names match your control points\n"
                "• Ensure traverse forms a connected network"
            )
        else:
            st.info("Please check your input data and ensure you have a valid traverse network.")

def show_export_options():
    """Export and save options"""
    st.markdown('<h2 class="section-header">Export & Save</h2>', unsafe_allow_html=True)
    
    # Save/Load session data
    st.markdown("### Session Management")
    
    col1, col2 = st.columns(2)
    
    with col1:
        if st.button("💾 Save Progress", use_container_width=True):
            session_data = {
                'project_details': st.session_state.project_details,
                'known_points': [
                    {
                        'name': p.name,
                        'northing': p.northing,
                        'easting': p.easting,
                        'point_type': p.point_type,
                        'description': p.description
                    } for p in st.session_state.known_points
                ],
                'traverse_segments': [
                    {
                        'from_point': s.from_point,
                        'to_point': s.to_point,
                        'bearing_deg': s.bearing_deg,
                        'bearing_min': s.bearing_min,
                        'bearing_sec': s.bearing_sec,
                        'distance': s.distance
                    } for s in st.session_state.traverse_segments
                ],
                'placing_points': [
                    {
                        'name': p.name,
                        'northing': p.northing,
                        'easting': p.easting,
                        'point_type': p.point_type,
                        'description': p.description
                    } for p in st.session_state.placing_points
                ],
                'placing_pairs': st.session_state.placing_pairs,
                'boundary_points': st.session_state.boundary_points
            }
            
            session_json = json.dumps(session_data, indent=2)
            st.download_button(
                label="📁 Download Session File",
                data=session_json,
                file_name=f"compsurvey_session_{st.session_state.project_details.get('lr_number', 'unnamed')}.json",
                mime="application/json"
            )
    
    with col2:
        uploaded_file = st.file_uploader("📂 Load Previous Session", type=['json'])
        if uploaded_file is not None:
            try:
                session_data = json.load(uploaded_file)
                
                # Load project details
                st.session_state.project_details = session_data.get('project_details', {})
                
                # Load known points
                st.session_state.known_points = []
                for p_data in session_data.get('known_points', []):
                    point = Point(
                        p_data['name'], p_data['northing'], p_data['easting'],
                        p_data['point_type'], p_data['description']
                    )
                    st.session_state.known_points.append(point)
                
                # Load traverse segments
                st.session_state.traverse_segments = []
                for s_data in session_data.get('traverse_segments', []):
                    segment = TraverseSegment(
                        s_data['from_point'], s_data['to_point'],
                        s_data['bearing_deg'], s_data['bearing_min'], s_data['bearing_sec'],
                        s_data['distance']
                    )
                    st.session_state.traverse_segments.append(segment)
                
                # Load placing points
                st.session_state.placing_points = []
                for p_data in session_data.get('placing_points', []):
                    placing_point = PlacingPoint(
                        p_data['name'], p_data['northing'], p_data['easting'],
                        p_data['point_type'], p_data['description']
                    )
                    st.session_state.placing_points.append(placing_point)
                
                # Load placing pairs
                st.session_state.placing_pairs = session_data.get('placing_pairs', [])
                
                # Load boundary points
                st.session_state.boundary_points = session_data.get('boundary_points', [])
                
                # Rebuild calculator
                st.session_state.calculator = SurveyCalculator()
                for point in st.session_state.known_points:
                    st.session_state.calculator.add_known_point(point)
                for segment in st.session_state.traverse_segments:
                    st.session_state.calculator.add_traverse_segment(segment)
                for placing in st.session_state.placing_points:
                    st.session_state.calculator.add_placing_point(placing)
                st.session_state.calculator.set_boundary_points(st.session_state.boundary_points)
                
                st.success("✅ Session loaded successfully!")
                st.rerun()
                
            except Exception as e:
                st.error(f"❌ Error loading session: {str(e)}")
    
    # Excel export
    st.markdown("### Excel Export")
    
    if len(st.session_state.known_points) >= 2 and len(st.session_state.traverse_segments) > 0:
        st.success("✅ Ready to generate Excel compilation document")
        
        template_files = [
            p.name for p in Path(".").glob("*.xlsx")
            if not p.name.startswith("~$")
        ]
        default_template = None
        if "Lease Renewal _ 209_1865.xlsx" in template_files:
            default_template = "Lease Renewal _ 209_1865.xlsx"
        elif "Nairobi Block 41_67 Revised.xlsx" in template_files:
            default_template = "Nairobi Block 41_67 Revised.xlsx"
        elif template_files:
            default_template = template_files[0]
        
        if template_files:
            selected_template = st.selectbox(
                "Excel Template",
                options=template_files,
                index=template_files.index(default_template) if default_template in template_files else 0,
                help="Select the standard template to map output cells and formatting."
            )
        else:
            selected_template = None
            st.warning("No Excel template found in the project folder.")
        
        if st.button("📊 Generate Excel Document", use_container_width=True, type="primary"):
            try:
                with st.spinner("Generating Excel document..."):
                    # Calculate ray-trace results
                    results = st.session_state.calculator.calculate_ray_trace_adjustment()
                    
                    # Create Excel generator
                    generator = ExcelGenerator()
                    workbook = generator.create_workbook(
                        st.session_state.project_details,
                        st.session_state.calculator,
                        results,
                        st.session_state.boundary_points,
                        template_path=selected_template,
                        placing_pairs=st.session_state.placing_pairs
                    )
                    
                    # Save to bytes for download
                    from io import BytesIO
                    excel_buffer = BytesIO()
                    workbook.save(excel_buffer)
                    excel_buffer.seek(0)
                    
                    # Generate filename
                    lr_number = st.session_state.project_details.get('lr_number', 'survey')
                    filename = f"Survey_Compilation_{lr_number.replace('/', '_')}.xlsx"
                    
                    st.download_button(
                        label="📁 Download Excel Document",
                        data=excel_buffer.getvalue(),
                        file_name=filename,
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True
                    )
                    
                    st.success("✅ Excel document generated successfully!")
                    
                    # Show what's included
                    with st.expander("📋 Document Contents"):
                        st.write("**The Excel document includes:**")
                        st.write("- Index to Computations")
                        st.write("- Surveyor's Report")
                        st.write("- Final Coordinate List")
                        st.write("- Ray-Trace Computations")
                        st.write("- Bearing Sheet")
                        st.write("- Theoretical Layout Computations")
                        st.write("- Field Search and Field Placings Data")
                        st.write("- Demonstration Checks")
                        st.write("- Consistency Checks")
                        st.write("- Area Computations")
                        
                        # Show summary
                        bearing_swing_sign = "-" if any([results.bearing_swing_deg < 0, results.bearing_swing_min < 0, results.bearing_swing_sec < 0]) else ""
                        bearing_swing_display = f"{bearing_swing_sign}{abs(results.bearing_swing_deg)}° {abs(results.bearing_swing_min)}' {abs(results.bearing_swing_sec):.2f}"
                        
                        st.markdown("**Key Results:**")
                        st.write(f"• Bearing Swing: {bearing_swing_display}")
                        st.write(f"• Scale Factor: {results.scale_factor:.8f}")
                        st.write(f"• Misclosure: N={results.misclosure_north:.3f}m, E={results.misclosure_east:.3f}m")
                        
                        if len(st.session_state.boundary_points) >= 3:
                            try:
                                # Use all coordinates including placing points
                                all_coordinates = st.session_state.calculator.get_all_coordinates()
                                area_m2 = st.session_state.calculator.calculate_area(
                                    all_coordinates,
                                    st.session_state.boundary_points
                                )
                                area_ha = area_m2 / 10000
                                st.write(f"• Area: {area_m2:.4f} m² = {area_ha:.4f} Ha")
                            except:
                                pass
                    
            except Exception as e:
                st.error(f"❌ Error generating Excel document: {str(e)}")
                st.info("Please check your input data and try again.")
    else:
        st.warning("⚠️ Please complete the following before generating Excel:")
        if len(st.session_state.known_points) < 2:
            st.write("• Add at least 2 control points")
        if len(st.session_state.traverse_segments) == 0:
            st.write("• Add traverse segments")

if __name__ == "__main__":
    main()
