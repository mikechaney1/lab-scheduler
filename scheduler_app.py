"""
Lab Schedule Generator - Streamlit Interface
=============================================
A user-friendly interface for the healthcare scheduling constraint solver.

To run locally:
    pip install streamlit ortools pandas openpyxl
    streamlit run scheduler_app.py

Your browser will open automatically to localhost:8501
"""

import streamlit as st
import pandas as pd
from ortools.sat.python import cp_model
from io import BytesIO
from datetime import datetime, timedelta
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from typing import Dict, List, Optional
from dataclasses import dataclass, field
from enum import Enum

# ============================================================================
# PAGE CONFIG
# ============================================================================

st.set_page_config(
    page_title="Lab Schedule Generator",
    page_icon="🏥",
    layout="wide"
)

# ============================================================================
# DATA STRUCTURES
# ============================================================================

class EmployeeStatus(Enum):
    FT = "Full-Time"
    PT_WEEKEND = "Part-Time Weekend"

@dataclass
class Employee:
    id: int
    name: str
    status: EmployeeStatus
    competencies: List[str]
    weekend_rotation: Optional[int] = None
    pto_days: List[str] = field(default_factory=list)

DAYS = ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"]
WEEKDAYS = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday"]
WEEKEND_DAYS = ["Sunday", "Saturday"]

# ============================================================================
# SOLVER
# ============================================================================

class HealthcareScheduler:
    def __init__(self, employees: List[Employee], benches: List[str], 
                 coverage: Dict, current_rotation: int):
        self.employees = employees
        self.benches = benches
        self.coverage = coverage
        self.current_rotation = current_rotation
        self.model = cp_model.CpModel()
        self.shifts = {}
        
    def create_variables(self):
        for emp in self.employees:
            for day in DAYS:
                for bench in self.benches:
                    self.shifts[(emp.id, day, bench)] = self.model.NewBoolVar(
                        f"shift_e{emp.id}_d{day}_b{bench}"
                    )
    
    def add_competency_constraints(self):
        for emp in self.employees:
            for day in DAYS:
                for bench in self.benches:
                    if bench not in emp.competencies:
                        self.model.Add(self.shifts[(emp.id, day, bench)] == 0)
    
    def add_one_bench_per_day_constraint(self):
        for emp in self.employees:
            for day in DAYS:
                self.model.Add(
                    sum(self.shifts[(emp.id, day, bench)] for bench in self.benches) <= 1
                )
    
    def add_coverage_constraints(self):
        for day in DAYS:
            for bench in self.benches:
                required = self.coverage.get(day, {}).get(bench, 0)
                if required > 0:
                    coverage = sum(
                        self.shifts[(emp.id, day, bench)] 
                        for emp in self.employees
                    )
                    self.model.Add(coverage >= required)
    
    def add_ft_constraints(self):
        for emp in self.employees:
            if emp.status == EmployeeStatus.FT:
                weekly_shifts = sum(
                    self.shifts[(emp.id, day, bench)]
                    for day in DAYS
                    for bench in self.benches
                )
                self.model.Add(weekly_shifts == 5)
    
    def add_pt_weekend_constraint(self):
        for emp in self.employees:
            if emp.status == EmployeeStatus.PT_WEEKEND:
                for day in WEEKDAYS:
                    for bench in self.benches:
                        self.model.Add(self.shifts[(emp.id, day, bench)] == 0)
                
                for day in WEEKEND_DAYS:
                    self.model.Add(
                        sum(self.shifts[(emp.id, day, bench)] for bench in self.benches) == 1
                    )
    
    def add_weekend_rotation_constraint(self):
        for emp in self.employees:
            if emp.status == EmployeeStatus.FT and emp.weekend_rotation is not None:
                for day in WEEKEND_DAYS:
                    day_work = sum(
                        self.shifts[(emp.id, day, bench)] 
                        for bench in self.benches
                    )
                    if emp.weekend_rotation == self.current_rotation:
                        self.model.Add(day_work == 1)
                    else:
                        self.model.Add(day_work == 0)
    
    def add_pto_constraints(self):
        for emp in self.employees:
            for pto_day in emp.pto_days:
                if pto_day in DAYS:
                    for bench in self.benches:
                        self.model.Add(self.shifts[(emp.id, pto_day, bench)] == 0)
    
    def add_minimize_overstaffing_objective(self):
        overstaffing_penalties = []
        for day in DAYS:
            total_required = sum(self.coverage.get(day, {}).get(b, 0) for b in self.benches)
            total_scheduled = sum(
                self.shifts[(emp.id, day, bench)]
                for emp in self.employees
                for bench in self.benches
            )
            overstaffing = self.model.NewIntVar(0, len(self.employees), f"over_{day}")
            self.model.Add(overstaffing >= total_scheduled - total_required)
            overstaffing_penalties.append(overstaffing)
        self.model.Minimize(sum(overstaffing_penalties))
    
    def solve(self):
        self.create_variables()
        self.add_competency_constraints()
        self.add_one_bench_per_day_constraint()
        self.add_coverage_constraints()
        self.add_ft_constraints()
        self.add_pt_weekend_constraint()
        self.add_weekend_rotation_constraint()
        self.add_pto_constraints()
        self.add_minimize_overstaffing_objective()
        
        solver = cp_model.CpSolver()
        solver.parameters.max_time_in_seconds = 30.0
        status = solver.Solve(self.model)
        
        if status in [cp_model.OPTIMAL, cp_model.FEASIBLE]:
            return self._extract_solution(solver), status == cp_model.OPTIMAL
        return None, False
    
    def _extract_solution(self, solver) -> Dict:
        schedule = {day: {} for day in DAYS}
        for emp in self.employees:
            for day in DAYS:
                for bench in self.benches:
                    if solver.Value(self.shifts[(emp.id, day, bench)]) == 1:
                        schedule[day][emp.id] = bench
        return schedule

# ============================================================================
# EXCEL EXPORT
# ============================================================================

def create_excel_download(employees: List[Employee], solution: Dict, benches: List[str]) -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = "Schedule"
    
    # Styles
    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)
    
    # Color palette for benches
    colors = ["FFC7CE", "C6EFCE", "FFEB9C", "B4C6E7", "E2EFDA", "FCE4D6", "D9E1F2", "FFF2CC"]
    bench_fills = {bench: PatternFill(start_color=colors[i % len(colors)], 
                                       end_color=colors[i % len(colors)], 
                                       fill_type="solid") 
                   for i, bench in enumerate(benches)}
    
    thin_border = Border(
        left=Side(style='thin'), right=Side(style='thin'),
        top=Side(style='thin'), bottom=Side(style='thin')
    )
    
    # Headers
    headers = ["Status", "Employee"] + DAYS
    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=header)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center")
        cell.border = thin_border
    
    # Employee rows
    for row_idx, emp in enumerate(employees, 2):
        status = "FT" if emp.status == EmployeeStatus.FT else "PT Wknd"
        ws.cell(row=row_idx, column=1, value=status).border = thin_border
        ws.cell(row=row_idx, column=2, value=emp.name).border = thin_border
        
        for col_idx, day in enumerate(DAYS, 3):
            bench = solution.get(day, {}).get(emp.id, "")
            cell = ws.cell(row=row_idx, column=col_idx, value=bench)
            cell.alignment = Alignment(horizontal="center")
            cell.border = thin_border
            if bench in bench_fills:
                cell.fill = bench_fills[bench]
    
    # Totals section
    total_row = len(employees) + 3
    ws.cell(row=total_row, column=1, value="TOTALS").font = Font(bold=True)
    
    ws.cell(row=total_row + 1, column=2, value="Total")
    for col_idx, day in enumerate(DAYS, 3):
        count = len(solution.get(day, {}))
        ws.cell(row=total_row + 1, column=col_idx, value=count).alignment = Alignment(horizontal="center")
    
    for bench_idx, bench in enumerate(benches):
        ws.cell(row=total_row + 2 + bench_idx, column=2, value=bench)
        for col_idx, day in enumerate(DAYS, 3):
            count = sum(1 for b in solution.get(day, {}).values() if b == bench)
            cell = ws.cell(row=total_row + 2 + bench_idx, column=col_idx, value=count)
            cell.alignment = Alignment(horizontal="center")
            if bench in bench_fills:
                cell.fill = bench_fills[bench]
    
    # Column widths
    ws.column_dimensions['A'].width = 10
    ws.column_dimensions['B'].width = 15
    for col in range(3, 10):
        ws.column_dimensions[chr(64 + col)].width = 12
    
    # Save to bytes
    output = BytesIO()
    wb.save(output)
    output.seek(0)
    return output.getvalue()

# ============================================================================
# STREAMLIT UI
# ============================================================================

def main():
    st.title("🏥 Lab Schedule Generator")
    st.markdown("*Generate optimized schedules based on your constraints*")
    
    # Initialize session state
    if 'employees' not in st.session_state:
        st.session_state.employees = []
    if 'benches' not in st.session_state:
        st.session_state.benches = ["Chemistry", "Hematology", "Blood Bank", "Coag"]
    
    # Sidebar for setup
    with st.sidebar:
        st.header("⚙️ Setup")
        
        # Bench configuration
        st.subheader("Departments/Benches")
        bench_input = st.text_input(
            "Add a bench:", 
            placeholder="e.g., Microbiology"
        )
        if st.button("➕ Add Bench") and bench_input:
            if bench_input not in st.session_state.benches:
                st.session_state.benches.append(bench_input)
                st.rerun()
        
        # Show current benches with delete option
        st.write("**Current benches:**")
        for i, bench in enumerate(st.session_state.benches):
            col1, col2 = st.columns([3, 1])
            col1.write(f"• {bench}")
            if col2.button("🗑️", key=f"del_bench_{i}"):
                st.session_state.benches.remove(bench)
                st.rerun()
        
        st.divider()
        
        # Weekend rotation
        st.subheader("Weekend Rotation")
        current_rotation = st.selectbox(
            "Which rotation group is ON this week?",
            options=[1, 2, 3],
            index=0
        )
    
    # Main content area - tabs
    tab1, tab2, tab3 = st.tabs(["👥 Employees", "📊 Coverage Requirements", "🗓️ Generate Schedule"])
    
    # ========== TAB 1: EMPLOYEES ==========
    with tab1:
        st.header("Employee Roster")
        
        with st.expander("➕ Add New Employee", expanded=len(st.session_state.employees) == 0):
            col1, col2 = st.columns(2)
            
            with col1:
                emp_name = st.text_input("Employee Name", placeholder="e.g., John Smith")
                emp_status = st.selectbox(
                    "Status",
                    options=["Full-Time", "Part-Time Weekend"]
                )
            
            with col2:
                emp_competencies = st.multiselect(
                    "Competencies (benches they can work)",
                    options=st.session_state.benches
                )
                
                if emp_status == "Full-Time":
                    emp_rotation = st.selectbox(
                        "Weekend Rotation Group",
                        options=[1, 2, 3]
                    )
                else:
                    emp_rotation = None
            
            emp_pto = st.multiselect(
                "PTO Days (this schedule period)",
                options=DAYS
            )
            
            if st.button("✅ Add Employee"):
                if emp_name and emp_competencies:
                    new_id = len(st.session_state.employees) + 1
                    new_emp = Employee(
                        id=new_id,
                        name=emp_name,
                        status=EmployeeStatus.FT if emp_status == "Full-Time" else EmployeeStatus.PT_WEEKEND,
                        competencies=emp_competencies,
                        weekend_rotation=emp_rotation,
                        pto_days=emp_pto
                    )
                    st.session_state.employees.append(new_emp)
                    st.success(f"Added {emp_name}!")
                    st.rerun()
                else:
                    st.error("Please enter name and select at least one competency.")
        
        # Display current employees
        if st.session_state.employees:
            st.subheader(f"Current Roster ({len(st.session_state.employees)} employees)")
            
            # Create display dataframe
            emp_data = []
            for emp in st.session_state.employees:
                emp_data.append({
                    "ID": emp.id,
                    "Name": emp.name,
                    "Status": "FT" if emp.status == EmployeeStatus.FT else "PT Wknd",
                    "Competencies": ", ".join(emp.competencies),
                    "Weekend Rotation": emp.weekend_rotation if emp.weekend_rotation else "N/A",
                    "PTO": ", ".join(emp.pto_days) if emp.pto_days else "None"
                })
            
            df = pd.DataFrame(emp_data)
            st.dataframe(df, use_container_width=True, hide_index=True)
            
            # Delete employee option
            col1, col2 = st.columns([3, 1])
            with col1:
                emp_to_delete = st.selectbox(
                    "Select employee to remove:",
                    options=[emp.name for emp in st.session_state.employees]
                )
            with col2:
                st.write("")  # Spacing
                st.write("")  # Spacing
                if st.button("🗑️ Remove Employee"):
                    st.session_state.employees = [
                        e for e in st.session_state.employees if e.name != emp_to_delete
                    ]
                    # Reassign IDs
                    for i, emp in enumerate(st.session_state.employees):
                        emp.id = i + 1
                    st.rerun()
            
            if st.button("🗑️ Clear All Employees"):
                st.session_state.employees = []
                st.rerun()
        else:
            st.info("No employees added yet. Add your first employee above!")
    
    # ========== TAB 2: COVERAGE ==========
    with tab2:
        st.header("Coverage Requirements")
        st.markdown("*Set minimum staff needed per bench per day*")
        
        if not st.session_state.benches:
            st.warning("Add benches in the sidebar first!")
        else:
            # Initialize coverage in session state
            if 'coverage' not in st.session_state:
                st.session_state.coverage = {}
            
            # Quick presets
            st.subheader("Quick Setup")
            col1, col2, col3 = st.columns(3)
            with col1:
                weekday_default = st.number_input("Default weekday coverage (per bench)", 
                                                   min_value=0, max_value=10, value=2)
            with col2:
                weekend_default = st.number_input("Default weekend coverage (per bench)", 
                                                   min_value=0, max_value=10, value=1)
            with col3:
                st.write("")
                st.write("")
                if st.button("Apply Defaults"):
                    for day in DAYS:
                        st.session_state.coverage[day] = {}
                        default = weekend_default if day in WEEKEND_DAYS else weekday_default
                        for bench in st.session_state.benches:
                            st.session_state.coverage[day][bench] = default
                    st.rerun()
            
            st.divider()
            
            # Detailed coverage matrix
            st.subheader("Detailed Coverage Matrix")
            
            # Create input grid
            coverage_data = []
            for bench in st.session_state.benches:
                row = {"Bench": bench}
                for day in DAYS:
                    current_val = st.session_state.coverage.get(day, {}).get(bench, 1)
                    row[day] = current_val
                coverage_data.append(row)
            
            # Display as editable inputs
            cols = st.columns([1.5] + [1] * 7)
            cols[0].write("**Bench**")
            for i, day in enumerate(DAYS):
                cols[i + 1].write(f"**{day[:3]}**")
            
            for bench in st.session_state.benches:
                cols = st.columns([1.5] + [1] * 7)
                cols[0].write(bench)
                for i, day in enumerate(DAYS):
                    current_val = st.session_state.coverage.get(day, {}).get(bench, 1)
                    new_val = cols[i + 1].number_input(
                        f"{bench}_{day}",
                        min_value=0,
                        max_value=10,
                        value=current_val,
                        label_visibility="collapsed",
                        key=f"cov_{bench}_{day}"
                    )
                    if day not in st.session_state.coverage:
                        st.session_state.coverage[day] = {}
                    st.session_state.coverage[day][bench] = new_val
            
            # Show totals
            st.divider()
            st.write("**Daily Totals:**")
            totals_cols = st.columns([1.5] + [1] * 7)
            totals_cols[0].write("**TOTAL**")
            for i, day in enumerate(DAYS):
                total = sum(st.session_state.coverage.get(day, {}).values())
                totals_cols[i + 1].write(f"**{total}**")
    
    # ========== TAB 3: GENERATE ==========
    with tab3:
        st.header("Generate Schedule")
        
        # Validation checks
        ready = True
        issues = []
        
        if not st.session_state.employees:
            ready = False
            issues.append("❌ No employees added")
        else:
            ft_count = sum(1 for e in st.session_state.employees if e.status == EmployeeStatus.FT)
            pt_count = len(st.session_state.employees) - ft_count
            st.write(f"✅ {len(st.session_state.employees)} employees ({ft_count} FT, {pt_count} PT)")
        
        if not st.session_state.benches:
            ready = False
            issues.append("❌ No benches configured")
        else:
            st.write(f"✅ {len(st.session_state.benches)} benches configured")
        
        coverage_set = any(
            st.session_state.coverage.get(day, {}).get(bench, 0) > 0
            for day in DAYS
            for bench in st.session_state.benches
        )
        if not coverage_set:
            ready = False
            issues.append("❌ Coverage requirements not set")
        else:
            st.write("✅ Coverage requirements configured")
        
        for issue in issues:
            st.write(issue)
        
        st.divider()
        
        if ready:
            if st.button("🗓️ Generate Schedule", type="primary", use_container_width=True):
                with st.spinner("Solving constraints... This may take a few seconds."):
                    scheduler = HealthcareScheduler(
                        employees=st.session_state.employees,
                        benches=st.session_state.benches,
                        coverage=st.session_state.coverage,
                        current_rotation=current_rotation
                    )
                    
                    solution, is_optimal = scheduler.solve()
                
                if solution:
                    status = "OPTIMAL" if is_optimal else "FEASIBLE"
                    st.success(f"✅ {status} schedule found!")
                    
                    # Display schedule
                    st.subheader("Generated Schedule")
                    
                    # Build display dataframe
                    schedule_data = []
                    for emp in st.session_state.employees:
                        row = {
                            "Status": "FT" if emp.status == EmployeeStatus.FT else "PT Wknd",
                            "Employee": emp.name
                        }
                        for day in DAYS:
                            row[day] = solution.get(day, {}).get(emp.id, "")
                        schedule_data.append(row)
                    
                    schedule_df = pd.DataFrame(schedule_data)
                    st.dataframe(schedule_df, use_container_width=True, hide_index=True)
                    
                    # Totals
                    st.write("**Coverage Achieved:**")
                    totals_data = {"Metric": ["Total Staff"]}
                    for day in DAYS:
                        totals_data[day] = [len(solution.get(day, {}))]
                    
                    for bench in st.session_state.benches:
                        totals_data["Metric"].append(bench)
                        for day in DAYS:
                            count = sum(1 for b in solution.get(day, {}).values() if b == bench)
                            totals_data[day].append(count)
                    
                    totals_df = pd.DataFrame(totals_data)
                    st.dataframe(totals_df, use_container_width=True, hide_index=True)
                    
                    # Excel download
                    st.divider()
                    excel_bytes = create_excel_download(
                        st.session_state.employees,
                        solution,
                        st.session_state.benches
                    )
                    
                    st.download_button(
                        label="📥 Download Excel Schedule",
                        data=excel_bytes,
                        file_name=f"lab_schedule_{datetime.now().strftime('%Y%m%d')}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        type="primary"
                    )
                
                else:
                    st.error("❌ No valid schedule found with current constraints.")
                    st.write("""
                    **Possible reasons:**
                    - Not enough staff with required competencies
                    - Coverage requirements exceed available staff
                    - Too many people on PTO
                    - Weekend rotation doesn't have enough people
                    
                    **Try:**
                    - Reducing coverage requirements
                    - Adding more employees
                    - Cross-training employees on more benches
                    """)
        else:
            st.warning("Complete the setup above before generating a schedule.")
    
    # Footer
    st.divider()
    st.markdown(
        "<div style='text-align: center; color: gray;'>"
        "Lab Schedule Generator | Built with Python + OR-Tools + Streamlit"
        "</div>",
        unsafe_allow_html=True
    )

if __name__ == "__main__":
    main()
