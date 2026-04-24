"""
CompSurv - Core Survey Calculation Engine
Implements ray-trace adjustment and coordinate calculations for Kenyan survey standards
"""

import math
import numpy as np
from typing import Dict, List, Tuple, Optional
from dataclasses import dataclass


@dataclass
class Point:
    """Represents a survey point with coordinates and metadata"""
    name: str
    northing: float
    easting: float
    point_type: str = "I.P New"
    description: str = ""


@dataclass
class TraverseSegment:
    """Represents a traverse segment between two points"""
    from_point: str
    to_point: str
    bearing_deg: int
    bearing_min: int
    bearing_sec: float
    distance: float


@dataclass
class PlacingPoint:
    """Represents a boundary/placing point with coordinates from existing survey"""
    name: str
    northing: float
    easting: float
    point_type: str = "Boundary"
    description: str = "From existing survey plan"
    

@dataclass
class RayTraceResults:
    """Results from ray-trace adjustment calculations"""
    bearing_swing_deg: float
    bearing_swing_min: float
    bearing_swing_sec: float
    scale_factor: float
    misclosure_north: float
    misclosure_east: float
    adjusted_coordinates: Dict[str, Point]
    final_coordinates: Dict[str, Point]
    placing_points: Dict[str, PlacingPoint]


class SurveyCalculator:
    """Main class for survey calculations and ray-trace adjustments"""
    
    def __init__(self):
        self.known_points: Dict[str, Point] = {}
        self.traverse_segments: List[TraverseSegment] = []
        self.boundary_points: List[str] = []
        self.placing_points: Dict[str, PlacingPoint] = {}
    
    def add_known_point(self, point: Point):
        """Add a known control point"""
        self.known_points[point.name] = point
    
    def add_traverse_segment(self, segment: TraverseSegment):
        """Add a traverse segment"""
        self.traverse_segments.append(segment)
    
    def set_boundary_points(self, point_names: List[str]):
        """Set the boundary points for area calculation"""
        self.boundary_points = point_names
    
    def add_placing_point(self, placing_point: PlacingPoint):
        """Add a boundary/placing point from existing survey"""
        self.placing_points[placing_point.name] = placing_point
    
    @staticmethod
    def dms_to_decimal(degrees: int, minutes: int, seconds: float) -> float:
        """Convert degrees, minutes, seconds to decimal degrees"""
        decimal = abs(degrees) + minutes/60 + seconds/3600
        return decimal if degrees >= 0 else -decimal
    
    @staticmethod
    def decimal_to_dms(decimal: float) -> Tuple[int, int, float]:
        """Convert decimal degrees to degrees, minutes, seconds"""
        is_negative = decimal < 0
        decimal = abs(decimal)
        degrees = int(decimal)
        minutes_float = (decimal - degrees) * 60
        minutes = int(minutes_float)
        seconds = (minutes_float - minutes) * 60
        
        if is_negative:
            degrees = -degrees
        
        return degrees, minutes, round(seconds, 2)
    
    @staticmethod
    def normalize_bearing(bearing: float) -> float:
        """Normalize bearing to 0-360 degrees"""
        while bearing < 0:
            bearing += 360
        while bearing >= 360:
            bearing -= 360
        return bearing
    
    def propagate_coordinates(self, start_point: Point, bearing_decimal: float, 
                            distance: float) -> Tuple[float, float]:
        """Calculate new coordinates from starting point, bearing, and distance"""
        bearing_rad = math.radians(bearing_decimal)
        delta_n = distance * math.cos(bearing_rad)
        delta_e = distance * math.sin(bearing_rad)
        return start_point.northing + delta_n, start_point.easting + delta_e
    
    def calculate_bearing_between_points(self, point1: Point, point2: Point) -> float:
        """Calculate bearing between two points in decimal degrees"""
        delta_n = point2.northing - point1.northing
        delta_e = point2.easting - point1.easting
        
        bearing_rad = math.atan2(delta_e, delta_n)
        bearing_deg = math.degrees(bearing_rad)
        
        return self.normalize_bearing(bearing_deg)
    
    def calculate_distance_between_points(self, point1: Point, point2: Point) -> float:
        """Calculate distance between two points"""
        delta_n = point2.northing - point1.northing
        delta_e = point2.easting - point1.easting
        return math.sqrt(delta_n**2 + delta_e**2)
    
    def calculate_theoretical_coordinates(self) -> Dict[str, Point]:
        """Calculate theoretical coordinates by propagating from first known point"""
        if not self.known_points or not self.traverse_segments:
            raise ValueError("Need at least one known point and traverse segments")
        
        # Start from first known point
        start_point_name = list(self.known_points.keys())[0]
        current_point = self.known_points[start_point_name]
        
        theoretical_coords = {start_point_name: current_point}
        
        # Follow traverse segments in sequence
        processed_segments = set()
        max_iterations = len(self.traverse_segments) * 2  # Prevent infinite loops
        iteration = 0
        
        while len(processed_segments) < len(self.traverse_segments) and iteration < max_iterations:
            iteration += 1
            made_progress = False
            
            for i, segment in enumerate(self.traverse_segments):
                if i in processed_segments:
                    continue
                    
                if segment.from_point in theoretical_coords:
                    current_point = theoretical_coords[segment.from_point]
                    bearing_decimal = self.dms_to_decimal(
                        segment.bearing_deg, segment.bearing_min, segment.bearing_sec
                    )
                    
                    new_n, new_e = self.propagate_coordinates(
                        current_point, bearing_decimal, segment.distance
                    )
                    
                    theoretical_coords[segment.to_point] = Point(
                        name=segment.to_point,
                        northing=new_n,
                        easting=new_e,
                        point_type="I.P New"
                    )
                    
                    processed_segments.add(i)
                    made_progress = True
            
            if not made_progress:
                # Check if we can process segments in reverse (to_point to from_point)
                for i, segment in enumerate(self.traverse_segments):
                    if i in processed_segments:
                        continue
                        
                    if segment.to_point in theoretical_coords:
                        # Calculate backwards
                        current_point = theoretical_coords[segment.to_point]
                        bearing_decimal = self.dms_to_decimal(
                            segment.bearing_deg, segment.bearing_min, segment.bearing_sec
                        )
                        # Reverse bearing by 180 degrees
                        reverse_bearing = bearing_decimal + 180
                        if reverse_bearing >= 360:
                            reverse_bearing -= 360
                        
                        new_n, new_e = self.propagate_coordinates(
                            current_point, reverse_bearing, segment.distance
                        )
                        
                        theoretical_coords[segment.from_point] = Point(
                            name=segment.from_point,
                            northing=new_n,
                            easting=new_e,
                            point_type="I.P New"
                        )
                        
                        processed_segments.add(i)
                        made_progress = True
                        break
                
                if not made_progress:
                    break
        
        return theoretical_coords
    
    def calculate_ray_trace_adjustment(self) -> RayTraceResults:
        """Perform complete ray-trace adjustment calculation with Final Ray-trace computations"""
        if len(self.known_points) < 2:
            raise ValueError("Need at least 2 known points for ray-trace adjustment")
        
        # Get theoretical coordinates
        theoretical_coords = self.calculate_theoretical_coordinates()
        
        # Find end point (should be a known point that appears in theoretical coordinates)
        known_point_names = list(self.known_points.keys())
        start_point_name = known_point_names[0]
        
        # Look for a known point that's also in theoretical coordinates (excluding start point)
        end_point_names = [name for name in known_point_names 
                          if name in theoretical_coords and name != start_point_name]
        
        # If no direct connection, check if any traverse segment connects to a known point
        if not end_point_names:
            # Check if any segment ends at a known point
            for segment in self.traverse_segments:
                if segment.to_point in self.known_points and segment.to_point != start_point_name:
                    # Calculate theoretical coordinates for this known endpoint
                    if segment.from_point in theoretical_coords:
                        from_point = theoretical_coords[segment.from_point]
                        bearing_decimal = self.dms_to_decimal(
                            segment.bearing_deg, segment.bearing_min, segment.bearing_sec
                        )
                        new_n, new_e = self.propagate_coordinates(
                            from_point, bearing_decimal, segment.distance
                        )
                        theoretical_coords[segment.to_point] = Point(
                            name=segment.to_point,
                            northing=new_n,
                            easting=new_e,
                            point_type="I.P New"
                        )
                        end_point_names.append(segment.to_point)
                        break
        
        if not end_point_names:
            raise ValueError("No valid end point found for ray-trace adjustment. Ensure your traverse network connects your control points.")
        
        end_point_name = end_point_names[0]
        
        # Calculate misclosure
        theoretical_end = theoretical_coords[end_point_name]
        known_end = self.known_points[end_point_name]
        
        misclosure_n = known_end.northing - theoretical_end.northing
        misclosure_e = known_end.easting - theoretical_end.easting
        
        # Calculate bearing swing
        start_point_name = list(self.known_points.keys())[0]
        start_point = self.known_points[start_point_name]
        
        # Bearing by ray-trace (theoretical)
        bearing_theoretical = self.calculate_bearing_between_points(
            start_point, theoretical_end
        )
        
        # Bearing by datum (known coordinates)
        bearing_known = self.calculate_bearing_between_points(
            start_point, known_end
        )
        
        # Bearing swing = known - theoretical
        bearing_swing_decimal = bearing_known - bearing_theoretical
        
        # Normalize to ±180 degrees
        if bearing_swing_decimal > 180:
            bearing_swing_decimal -= 360
        elif bearing_swing_decimal < -180:
            bearing_swing_decimal += 360
        
        swing_deg, swing_min, swing_sec = self.decimal_to_dms(bearing_swing_decimal)
        
        # Calculate scale factor
        theoretical_distance = self.calculate_distance_between_points(
            start_point, theoretical_end
        )
        known_distance = self.calculate_distance_between_points(
            start_point, known_end
        )
        
        scale_factor = known_distance / theoretical_distance if theoretical_distance > 0 else 1.0
        
        # Apply Final Ray-trace computations with bearing swing and scale factor
        adjusted_coords, final_coords = self.apply_final_ray_trace_adjustments(
            theoretical_coords, bearing_swing_decimal, scale_factor, start_point_name
        )
        
        return RayTraceResults(
            bearing_swing_deg=swing_deg,
            bearing_swing_min=abs(swing_min),
            bearing_swing_sec=abs(swing_sec),
            scale_factor=scale_factor,
            misclosure_north=misclosure_n,
            misclosure_east=misclosure_e,
            adjusted_coordinates=adjusted_coords,
            final_coordinates=final_coords,
            placing_points=self.placing_points.copy()
        )
    
    def apply_final_ray_trace_adjustments(self, theoretical_coords: Dict[str, Point], 
                                          bearing_swing_decimal: float, scale_factor: float,
                                          start_point_name: str) -> tuple[Dict[str, Point], Dict[str, Point]]:
        """Apply Final Ray-trace computations with bearing swing and scale factor"""
        adjusted_coords = {}
        final_coords = {}
        
        # Start from first known point
        current_point = self.known_points[start_point_name]
        adjusted_coords[start_point_name] = current_point
        final_coords[start_point_name] = current_point
        
        # Apply adjustments to each traverse segment
        for segment in self.traverse_segments:
            if segment.from_point in adjusted_coords:
                from_point = adjusted_coords[segment.from_point]
                
                # Apply bearing swing and scale factor adjustments
                original_bearing = self.dms_to_decimal(
                    segment.bearing_deg, segment.bearing_min, segment.bearing_sec
                )
                adjusted_bearing = original_bearing + bearing_swing_decimal
                adjusted_distance = segment.distance * scale_factor
                
                # Calculate new coordinates with adjustments
                new_n, new_e = self.propagate_coordinates(
                    from_point, adjusted_bearing, adjusted_distance
                )
                
                # Store adjusted coordinates
                adjusted_point = Point(
                    name=segment.to_point,
                    northing=new_n,
                    easting=new_e,
                    point_type="I.P New",
                    description="Final Ray-trace Adjusted"
                )
                
                adjusted_coords[segment.to_point] = adjusted_point
                final_coords[segment.to_point] = adjusted_point
        
        # Handle known control points
        for name, point in self.known_points.items():
            if name not in adjusted_coords:
                adjusted_coords[name] = point
                final_coords[name] = point
        
        return adjusted_coords, final_coords
    
    def calculate_area(self, coordinates: Dict[str, Point], 
                      boundary_sequence: List[str]) -> float:
        """Calculate area using shoelace formula"""
        if len(boundary_sequence) < 3:
            raise ValueError("Need at least 3 points for area calculation")
        
        # Extract coordinates in sequence
        coords = []
        for point_name in boundary_sequence:
            if point_name in coordinates:
                point = coordinates[point_name]
                coords.append((point.northing, point.easting))
            elif point_name in self.placing_points:
                point = self.placing_points[point_name]
                coords.append((point.northing, point.easting))
            else:
                raise ValueError(f"Point {point_name} not found in coordinates")
        
        # Close the polygon if not already closed
        if coords[0] != coords[-1]:
            coords.append(coords[0])
        
        # Shoelace formula
        area = 0.0
        n = len(coords) - 1  # Exclude the duplicate closing point
        
        for i in range(n):
            j = (i + 1) % n
            area += coords[i][0] * coords[j][1]
            area -= coords[j][0] * coords[i][1]
        
        return abs(area) / 2.0
    
    def get_all_coordinates(self) -> Dict[str, Point]:
        """Get all coordinates including control, traverse, and placing points"""
        all_coords = {}
        
        # Add known control points
        all_coords.update(self.known_points)
        
        # Add placing points as Points for compatibility
        for name, placing_point in self.placing_points.items():
            all_coords[name] = Point(
                name=placing_point.name,
                northing=placing_point.northing,
                easting=placing_point.easting,
                point_type=placing_point.point_type,
                description=placing_point.description
            )
        
        return all_coords


# Example usage and testing
if __name__ == "__main__":
    # Create calculator instance
    calc = SurveyCalculator()
    
    # Add known points from the Excel example
    calc.add_known_point(Point("1865S", -139886.140, -21829.672, "I.P.C Old", "F/R No. 172/127"))
    calc.add_known_point(Point("E7", -139805.13, -21799.36, "I.P. Old", "F/R No. 172/127"))
    
    # Add traverse segments
    segments = [
        TraverseSegment("1865S", "Bn1", 284, 54, 57, 19.088),
        TraverseSegment("Bn1", "Bn2", 28, 16, 43, 31.350),
        TraverseSegment("Bn2", "Bn3", 77, 33, 45, 48.749),
        TraverseSegment("Bn3", "Bn4", 323, 14, 36, 40.374),
        TraverseSegment("Bn4", "E7", 62, 13, 38, 11.960)
    ]
    
    for segment in segments:
        calc.add_traverse_segment(segment)
    
    # Add placing points from the Excel example (boundary points from existing survey)
    placing_points = [
        PlacingPoint("Tr1", -139861.158, -21851.569, "Boundary", "From F/R plan"),
        PlacingPoint("Tr2", -139856.845, -21851.305, "Boundary", "From F/R plan"),
        PlacingPoint("K2a", -139813.369, -21802.170, "Boundary", "From F/R plan"),
        PlacingPoint("K2b", -139813.638, -21797.949, "Boundary", "From F/R plan"),
        PlacingPoint("K1", -139838.671, -21776.031, "Boundary", "From F/R plan")
    ]
    
    for placing_point in placing_points:
        calc.add_placing_point(placing_point)
    
    # Calculate ray-trace adjustment
    try:
        results = calc.calculate_ray_trace_adjustment()
        print(f"Bearing Swing: {results.bearing_swing_deg}° {results.bearing_swing_min}' {results.bearing_swing_sec}\"")
        print(f"Scale Factor: {results.scale_factor:.8f}")
        print(f"Misclosure: N={results.misclosure_north:.3f}m, E={results.misclosure_east:.3f}m")
        
        # Print Final Ray-trace coordinates
        print("\nFinal Ray-trace Coordinates:")
        for name, point in results.final_coordinates.items():
            print(f"{name}: N={point.northing:.3f}, E={point.easting:.3f}")
        
        # Test area calculation with boundary points including placing points
        boundary_points = ["1865S", "Tr1", "Tr2", "K2a", "K2b", "K1"]
        
        # Set boundary for area calculation
        calc.set_boundary_points(boundary_points)
        
        area_m2 = calc.calculate_area(calc.get_all_coordinates(), boundary_points)
        area_ha = area_m2 / 10000
        print(f"\nArea: {area_m2:.4f} m² = {area_ha:.4f} Ha")
        
    except Exception as e:
        print(f"Error: {e}")