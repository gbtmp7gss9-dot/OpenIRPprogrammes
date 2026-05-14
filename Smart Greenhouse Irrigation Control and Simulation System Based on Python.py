"""
	Greenhouse Irrigation Automatic Control System
	A comprehensive simulation and control software for greenhouse irrigation
	"""
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import matplotlib.pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg, NavigationToolbar2Tk
from matplotlib.figure import Figure
import matplotlib.patches as mpatches
import numpy as np
import pandas as pd
from datetime import datetime, timedelta
import json
import os
import threading
import time
from collections import deque
import math
import random
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.chart import LineChart, Reference
from openpyxl.drawing.image import Image as XLImage
import io

# Configure matplotlib for better appearance
plt.style.use('dark_background')
plt.rcParams['figure.facecolor'] = '#0a0e17'
plt.rcParams['axes.facecolor'] = '#131a2b'
plt.rcParams['axes.edgecolor'] = '#2d4a6f'
plt.rcParams['text.color'] = '#ffffff'
plt.rcParams['xtick.color'] = '#7eb8da'
plt.rcParams['ytick.color'] = '#7eb8da'
plt.rcParams['grid.color'] = '#2d4a6f'
plt.rcParams['grid.alpha'] = 0.3

class SimulationEngine:
    """Physics-based simulation engine for soil moisture dynamics"""
    def __init__(self):
        self.soil_types = {
            'Sandy': {'retention': 0.3, 'permeability': 0.8},
            'Loam': {'retention': 0.5, 'permeability': 0.5},
            'Clay': {'retention': 0.7, 'permeability': 0.3}
        }
        self.crop_types = {
            'Tomato': {'water_need': 0.15, 'optimal_range': (25, 40)},
            'Cucumber': {'water_need': 0.18, 'optimal_range': (30, 45)},
            'Lettuce': {'water_need': 0.12, 'optimal_range': (35, 50)},
            'Pepper': {'water_need': 0.14, 'optimal_range': (28, 42)}
        }

    def calculate_evaporation(self, temperature, humidity, wind_speed):
        """Calculate evaporation rate based on environmental factors"""
        base_evap = 0.02 * (temperature / 25) * (100 / max(humidity, 10))
        wind_factor = 1 + (wind_speed / 10) * 0.3
        return min(base_evap * wind_factor, 0.15)

    def calculate_crop_water_uptake(self, crop_type, current_moisture):
        """Calculate water uptake by crops"""
        if crop_type not in self.crop_types:
            return 0.05
        need = self.crop_types[crop_type]['water_need']
        if current_moisture < 20:
            need *= (current_moisture / 20)
        return need

    def simulate_irrigation_response(self, current_moisture, soil_type, duration, flow_rate=10):
        """Simulate moisture increase during irrigation"""
        if soil_type not in self.soil_types:
            soil_type = 'Loam'
        retention = self.soil_types[soil_type]['retention']
        max_capacity = 80 + retention * 20
        water_added = flow_rate * duration * retention * 0.5
        new_moisture = current_moisture + water_added
        if new_moisture > max_capacity:
            drainage = (new_moisture - max_capacity) * 0.8
            new_moisture = max_capacity + (new_moisture - max_capacity) * 0.2
        return min(new_moisture, 95)

class GreenhouseZone:
    """Represents a single greenhouse zone/plot"""
    def __init__(self, name, soil_type='Loam', crop_type='Tomato'):
        self.name = name
        self.soil_type = soil_type
        self.crop_type = crop_type
        self.moisture = random.uniform(40, 60)
        self.temperature = 25
        self.humidity = 60
        self.wind_speed = 2
        self.valve_state = False
        self.valve_fault = False
        self.sensor_fault = False
        self.irrigation_active = False
        self.irrigation_start_time = None
        self.irrigation_duration = 0
        self.target_duration = 0
        self.lower_threshold = 30
        self.upper_threshold = 50
        self.max_irrigation_time = 300
        self.control_mode = 'auto'
        self.history_length = 500
        self.time_history = deque(maxlen=self.history_length)
        self.moisture_history = deque(maxlen=self.history_length)
        self.temp_history = deque(maxlen=self.history_length)
        self.irrigation_events = []
        self.engine = SimulationEngine()

    def update(self, dt, sim_speed=1):
        """Update zone state based on physics model"""
        if self.sensor_fault:
            if random.random() < 0.1:
                self.moisture += random.uniform(-10, 10)
                self.moisture = max(0, min(100, self.moisture))
            return
        effective_dt = dt * sim_speed
        if self.irrigation_active:
            elapsed = (datetime.now() - self.irrigation_start_time).total_seconds()
            if self.valve_fault and random.random() < 0.3:
                pass
            else:
                increment = self.engine.simulate_irrigation_response(
                    0, self.soil_type, effective_dt, flow_rate=5
                )
                self.moisture = min(95, self.moisture + increment - 0.01)
            if elapsed >= self.target_duration or self.moisture >= self.upper_threshold:
                self.stop_irrigation()
        else:
            evaporation = self.engine.calculate_evaporation(
                self.temperature, self.humidity, self.wind_speed
            ) * effective_dt
            crop_uptake = self.engine.calculate_crop_water_uptake(
                self.crop_type, self.moisture
            ) * effective_dt
            soil_factor = self.engine.soil_types.get(self.soil_type, 
                            self.engine.soil_types['Loam'])['retention']
            total_loss = (evaporation + crop_uptake) / soil_factor
            self.moisture = max(5, self.moisture - total_loss)
        now = datetime.now()
        self.time_history.append(now)
        self.moisture_history.append(self.moisture)
        self.temp_history.append(self.temperature)

    def start_irrigation(self, duration=None):
        """Start irrigation for this zone"""
        if self.irrigation_active:
            return False
        self.irrigation_active = True
        self.valve_state = True
        self.irrigation_start_time = datetime.now()
        self.target_duration = duration if duration else self.max_irrigation_time
        return True

    def stop_irrigation(self):
        """Stop irrigation and record event"""
        if not self.irrigation_active:
            return
        self.irrigation_active = False
        self.valve_state = False
        if self.irrigation_start_time:
            actual_duration = (datetime.now() - self.irrigation_start_time).total_seconds()
            history_len = len(self.moisture_history)
            idx = max(0, history_len - int(actual_duration))
            moisture_before = self.moisture_history[idx] if history_len > 0 else self.moisture
            self.irrigation_events.append({
                'start': self.irrigation_start_time,
                'end': datetime.now(),
                'duration': actual_duration,
                'moisture_before': moisture_before,
                'moisture_after': self.moisture,
                'processed': False
            })
        self.irrigation_start_time = None

class DataExporter:
    """Handles data export to Excel files"""
    def __init__(self, base_dir=None):
        self.base_dir = base_dir or os.getcwd()
        self.data_folder = os.path.join(self.base_dir, "Irrigation_Data")
        self.ensure_data_folder()
        self.excel_path = os.path.join(self.data_folder, "irrigation_records.xlsx")
        self.initialize_excel()

    def ensure_data_folder(self):
        """Create data folder if it doesn't exist"""
        if not os.path.exists(self.data_folder):
            os.makedirs(self.data_folder, exist_ok=True)
            print(f"Created data folder: {self.data_folder}")

    def initialize_excel(self):
        """Initialize Excel file with headers"""
        if not os.path.exists(self.excel_path):
            wb = Workbook()
            ws1 = wb.active
            ws1.title = "Irrigation Records"
            headers1 = ["Record ID", "Timestamp", "Zone Name", "Soil Type", "Crop Type",
                       "Duration (s)", "Moisture Before (%)", "Moisture After (%)",
                       "Moisture Change (%)", "Control Mode", "Trigger Reason"]
            ws1.append(headers1)
            self.style_header(ws1)
            ws2 = wb.create_sheet("Zone Status")
            headers2 = ["Timestamp", "Zone Name", "Temperature (°C)", "Air Humidity (%)",
                       "Soil Moisture (%)", "Valve State", "Control Mode", 
                       "Lower Threshold", "Upper Threshold"]
            ws2.append(headers2)
            self.style_header(ws2)
            ws3 = wb.create_sheet("System Events")
            headers3 = ["Timestamp", "Event Type", "Zone", "Description", "Severity"]
            ws3.append(headers3)
            self.style_header(ws3)
            wb.save(self.excel_path)
            print(f"Initialized Excel file: {self.excel_path}")

    def style_header(self, worksheet):
        """Apply styling to header row"""
        header_fill = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
        header_font = Font(bold=True, color="FFFFFF", size=11)
        border = Border(
            left=Side(style='thin', color='2D4A6F'),
            right=Side(style='thin', color='2D4A6F'),
            top=Side(style='thin', color='2D4A6F'),
            bottom=Side(style='thin', color='2D4A6F')
        )
        for cell in worksheet[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal='center', vertical='center')
            cell.border = border
        for column in worksheet.columns:
            max_length = 0
            column_letter = column[0].column_letter
            for cell in column:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(str(cell.value))
                except:
                    pass
            adjusted_width = min(max_length + 2, 40)
            worksheet.column_dimensions[column_letter].width = adjusted_width

    def add_irrigation_record(self, zone, event_data, trigger_reason="Automatic"):
        """Add an irrigation record to Excel"""
        try:
            wb = load_workbook(self.excel_path)
            ws = wb["Irrigation Records"]
            record_id = ws.max_row
            moisture_change = event_data['moisture_after'] - event_data['moisture_before']
            row = [
                record_id,
                datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                zone.name,
                zone.soil_type,
                zone.crop_type,
                round(event_data['duration'], 1),
                round(event_data['moisture_before'], 2),
                round(event_data['moisture_after'], 2),
                round(moisture_change, 2),
                zone.control_mode.title(),
                trigger_reason
            ]
            ws.append(row)
            wb.save(self.excel_path)
            print(f"Added irrigation record for {zone.name}")
            return True
        except Exception as e:
            print(f"Error adding record: {e}")
            return False

    def add_zone_status(self, zones):
        """Record current status of all zones"""
        try:
            wb = load_workbook(self.excel_path)
            ws = wb["Zone Status"]
            timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            for zone in zones:
                row = [
                    timestamp,
                    zone.name,
                    zone.temperature,
                    zone.humidity,
                    round(zone.moisture, 2),
                    "OPEN" if zone.valve_state else "CLOSED",
                    zone.control_mode.title(),
                    zone.lower_threshold,
                    zone.upper_threshold
                ]
                ws.append(row)
            wb.save(self.excel_path)
        except Exception as e:
            print(f"Error logging status: {e}")

    def add_system_event(self, event_type, zone_name, description, severity="INFO"):
        """Log a system event"""
        try:
            wb = load_workbook(self.excel_path)
            ws = wb["System Events"]
            row = [
                datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                event_type,
                zone_name,
                description,
                severity
            ]
            ws.append(row)
            wb.save(self.excel_path)
        except Exception as e:
            print(f"Error logging event: {e}")

class ModernButton(tk.Canvas):
    """Custom modern button with gradient effect"""
    def __init__(self, parent, text, command=None, width=120, height=40, 
                 bg_color="#1a73e8", hover_color="#1557b0", text_color="white",
                 corner_radius=8, font_size=11, **kwargs):
        super().__init__(parent, width=width, height=height, 
                        highlightthickness=0, **kwargs)
        self.command = command
        self.width = width
        self.height = height
        self.bg_color = bg_color
        self.hover_color = hover_color
        self.text_color = text_color
        self.corner_radius = corner_radius
        self.font_size = font_size
        self.current_color = bg_color
        self.text = text
        self.draw_button()
        self.bind("<Enter>", self.on_enter)
        self.bind("<Leave>", self.on_leave)
        self.bind("<Button-1>", self.on_click)

    def draw_button(self):
        self.delete("all")
        r = self.corner_radius
        points = [
            r, 0, self.width - r, 0,
            self.width, r, self.width, self.height - r,
            self.width - r, self.height, r, self.height,
            0, self.height - r, 0, r
        ]
        self.create_polygon(points, fill=self.current_color, smooth=True)
        highlight_points = [
            r + 2, 2, self.width - r - 2, 2,
            self.width - 2, r + 2, self.width - 2, self.height // 3,
            2, self.height // 3, 2, r + 2
        ]
        self.create_polygon(highlight_points, fill="", outline="")
        self.create_text(self.width // 2, self.height // 2, 
                        text=self.text, fill=self.text_color,
                        font=("Segoe UI", self.font_size, "bold"))

    def on_enter(self, e):
        self.current_color = self.hover_color
        self.draw_button()
        self.config(cursor="hand2")

    def on_leave(self, e):
        self.current_color = self.bg_color
        self.draw_button()

    def on_click(self, e):
        if self.command:
            self.command()

class GaugeWidget(tk.Canvas):
    """Circular gauge widget for displaying values"""
    def __init__(self, parent, title, value=0, min_val=0, max_val=100,
                 width=180, height=180, unit="%", **kwargs):
        super().__init__(parent, width=width, height=height,
                        highlightthickness=0, bg='#0a0e17', **kwargs)
        self.title = title
        self.value = value
        self.min_val = min_val
        self.max_val = max_val
        self.unit = unit
        self.width = width
        self.height = height
        self.center_x = width // 2
        self.center_y = height // 2 + 10
        self.radius = min(width, height) // 2 - 25
        self.colors = {
            'bg': '#131a2b',
            'arc_bg': '#1e2d45',
            'arc_low': '#ff6b6b',
            'arc_mid': '#ffd93d',
            'arc_high': '#6bcb77',
            'text': '#ffffff',
            'title': '#8899aa'
        }
        self.draw_gauge()

    def draw_gauge(self):
        self.delete("all")
        cx, cy = self.center_x, self.center_y
        r = self.radius
        start_angle = -210
        extent = 240
        self.create_arc(cx - r, cy - r, cx + r, cy + r,
                       start=start_angle, extent=extent,
                       style=tk.ARC, outline=self.colors['arc_bg'],
                       width=12)
        value_ratio = (self.value - self.min_val) / (self.max_val - self.min_val)
        value_extent = value_ratio * extent
        if self.value < 30:
            color = self.colors['arc_low']
        elif self.value < 70:
            color = self.colors['arc_mid']
        else:
            color = self.colors['arc_high']
        if value_extent > 0:
            self.create_arc(cx - r, cy - r, cx + r, cy + r,
                           start=start_angle, extent=value_extent,
                           style=tk.ARC, outline=color,
                           width=12)
        inner_r = r - 20
        self.create_oval(cx - inner_r//2, cy - inner_r//2,
                        cx + inner_r//2, cy + inner_r//2,
                        fill=self.colors['bg'], outline='')
        self.create_text(cx, cy + 5, text=f"{self.value:.1f}",
                        fill=self.colors['text'],
                        font=("Consolas", 18, "bold"))
        self.create_text(cx, cy + 25, text=self.unit,
                        fill=self.colors['title'],
                        font=("Segoe UI", 9))
        self.create_text(cx, cy + r + 20, text=self.title,
                        fill=self.colors['title'],
                        font=("Segoe UI", 10, "bold"))

    def set_value(self, value):
        self.value = max(self.min_val, min(self.max_val, value))
        self.draw_gauge()

class StatusIndicator(tk.Canvas):
    """LED-style status indicator"""
    def __init__(self, parent, label, width=100, height=50, **kwargs):
        super().__init__(parent, width=width, height=height,
                        highlightthickness=0, bg='#0a0e17', **kwargs)
        self.label = label
        self.width = width
        self.height = height
        self.state = False
        self.status_colors = {
            'on': '#00ff88',
            'off': '#445566',
            'fault': '#ff4444',
            'warning': '#ffaa00'
        }
        self.current_color = self.status_colors['off']
        self.draw_indicator()

    def draw_indicator(self):
        self.delete("all")
        led_x, led_y = 20, self.height // 2
        led_r = 10
        if self.state or self.current_color != self.status_colors['off']:
            for i in range(3, 0, -1):
                glow_r = led_r + i * 3
                alpha = hex(int(255 * (0.2 / i)))[2:].zfill(2)
                glow_color = self.current_color[:-2] + alpha if len(self.current_color) == 7 else self.current_color
                self.create_oval(led_x - glow_r, led_y - glow_r,
                               led_x + glow_r, led_y + glow_r,
                               fill='', outline=self.current_color,
                               width=2)
        self.create_oval(led_x - led_r, led_y - led_r,
                        led_x + led_r, led_y + led_r,
                        fill=self.current_color, outline='')
        self.create_text(55, self.height // 2, text=self.label,
                        fill='#aabbcc', font=("Segoe UI", 10),
                        anchor='w')

    def set_state(self, state, status='normal'):
        self.state = state
        if status == 'fault':
            self.current_color = self.status_colors['fault']
        elif status == 'warning':
            self.current_color = self.status_colors['warning']
        elif state:
            self.current_color = self.status_colors['on']
        else:
            self.current_color = self.status_colors['off']
        self.draw_indicator()

class IrrigationSystemApp:
    """Main application class for Greenhouse Irrigation Control System"""
    def __init__(self, root):
        self.root = root
        self.root.title("🌱 SmartGreen IRP - Intelligent Irrigation Control System")
        self.root.geometry("1400x900")
        self.root.minsize(1200, 800)
        self.colors = {
            'bg_dark': '#0a0e17',
            'bg_medium': '#131a2b',
            'bg_light': '#1e2d45',
            'accent_blue': '#00d4ff',
            'accent_green': '#00ff88',
            'accent_orange': '#ff9f43',
            'accent_red': '#ff6b6b',
            'accent_purple': '#a855f7',
            'text_primary': '#ffffff',
            'text_secondary': '#8899aa',
            'border': '#2d4a6f',
            'success': '#22c55e',
            'warning': '#f59e0b',
            'error': '#ef4444'
        }
        self.root.configure(bg=self.colors['bg_dark'])
        self.zones = []
        self.selected_zone = None
        self.running = False
        self.simulation_speed = 1
        self.update_interval = 100
        self.exporter = DataExporter()
        self.setup_styles()
        self.create_main_layout()
        self.create_default_zones()
        self.last_update = time.time()
        self.update_simulation()

    def setup_styles(self):
        """Configure ttk styles for modern look"""
        self.style = ttk.Style()
        self.style.theme_use('clam')
        self.style.configure('Dark.TFrame', background=self.colors['bg_dark'])
        self.style.configure('Medium.TFrame', background=self.colors['bg_medium'])
        self.style.configure('Light.TFrame', background=self.colors['bg_light'])
        self.style.configure('Title.TLabel', 
                            background=self.colors['bg_dark'],
                            foreground=self.colors['text_primary'],
                            font=('Segoe UI', 14, 'bold'))
        self.style.configure('Subtitle.TLabel',
                            background=self.colors['bg_medium'],
                            foreground=self.colors['text_secondary'],
                            font=('Segoe UI', 10))
        self.style.configure('Value.TLabel',
                            background=self.colors['bg_medium'],
                            foreground=self.colors['accent_blue'],
                            font=('Consolas', 16, 'bold'))
        self.style.configure('Modern.TCombobox',
                            fieldbackground=self.colors['bg_light'],
                            background=self.colors['bg_light'],
                            foreground=self.colors['text_primary'])
        self.style.map('Modern.TCombobox',
                      fieldbackground=[('readonly', self.colors['bg_light'])],
                      selectbackground=[('readonly', self.colors['accent_blue'])],
                      selectforeground=[('readonly', self.colors['bg_dark'])])
        self.style.configure('Modern.TEntry',
                            fieldbackground=self.colors['bg_light'],
                            foreground=self.colors['text_primary'])
        self.style.configure('Modern.TSpinbox',
                            fieldbackground=self.colors['bg_light'],
                            foreground=self.colors['text_primary'])

    def create_main_layout(self):
        """Create the main application layout"""
        self.main_container = tk.Frame(self.root, bg=self.colors['bg_dark'])
        self.main_container.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        self.create_header()
        content_frame = tk.Frame(self.main_container, bg=self.colors['bg_dark'])
        content_frame.pack(fill=tk.BOTH, expand=True, pady=(10, 0))
        left_panel = tk.Frame(content_frame, bg=self.colors['bg_medium'], width=350)
        left_panel.pack(side=tk.LEFT, fill=tk.BOTH, expand=False, padx=(0, 10))
        left_panel.pack_propagate(False)
        self.create_control_panel(left_panel)
        center_panel = tk.Frame(content_frame, bg=self.colors['bg_dark'])
        center_panel.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(0, 10))
        self.create_visualization_panel(center_panel)
        right_panel = tk.Frame(content_frame, bg=self.colors['bg_medium'], width=320)
        right_panel.pack(side=tk.RIGHT, fill=tk.BOTH, expand=False)
        right_panel.pack_propagate(False)
        self.create_zones_panel(right_panel)

    def create_header(self):
        """Create the application header"""
        header = tk.Frame(self.main_container, bg=self.colors['bg_medium'], height=70)
        header.pack(fill=tk.X)
        header.pack_propagate(False)
        logo_frame = tk.Frame(header, bg=self.colors['bg_medium'])
        logo_frame.pack(side=tk.LEFT, padx=20, pady=10)
        title_label = tk.Label(logo_frame, 
                              text="⚡ SmartGreen IRP",
                              font=('Segoe UI', 22, 'bold'),
                              fg=self.colors['accent_blue'],
                              bg=self.colors['bg_medium'])
        title_label.pack(anchor='w')
        subtitle_label = tk.Label(logo_frame,
                                 text="Intelligent Irrigation Control System v2.0",
                                 font=('Segoe UI', 10),
                                 fg=self.colors['text_secondary'],
                                 bg=self.colors['bg_medium'])
        subtitle_label.pack(anchor='w')
        status_frame = tk.Frame(header, bg=self.colors['bg_medium'])
        status_frame.pack(side=tk.RIGHT, padx=20, pady=15)
        self.running_indicator = StatusIndicator(status_frame, "SYSTEM", width=90, height=35)
        self.running_indicator.pack(side=tk.LEFT, padx=5)
        speed_frame = tk.Frame(status_frame, bg=self.colors['bg_medium'])
        speed_frame.pack(side=tk.LEFT, padx=10)
        speed_label = tk.Label(speed_frame, text="Speed:", 
                              fg=self.colors['text_secondary'],
                              bg=self.colors['bg_medium'],
                              font=('Segoe UI', 9))
        speed_label.pack(side=tk.LEFT)
        self.speed_var = tk.StringVar(value="1x")
        speed_combo = ttk.Combobox(speed_frame, textvariable=self.speed_var,
                                   values=["0.5x", "1x", "5x", "10x", "50x"],
                                   width=5, state='readonly',
                                   style='Modern.TCombobox')
        speed_combo.pack(side=tk.LEFT, padx=5)
        speed_combo.bind('<<ComboboxSelected>>', self.on_speed_change)

    def create_control_panel(self, parent):
        """Create the control panel with all controls - 修复版，确保完整显示"""
        title_frame = tk.Frame(parent, bg=self.colors['bg_light'], height=45)
        title_frame.pack(fill=tk.X)
        title_frame.pack_propagate(False)
        tk.Label(title_frame, text="🎛️ CONTROL PANEL",
                font=('Segoe UI', 12, 'bold'),
                fg=self.colors['text_primary'],
                bg=self.colors['bg_light']).pack(pady=12)
        # 修复滚动容器 - 改用更稳定的实现
        canvas = tk.Canvas(parent, bg=self.colors['bg_medium'], highlightthickness=0)
        scrollbar = ttk.Scrollbar(parent, orient="vertical", command=canvas.yview)
        scrollable_frame = tk.Frame(canvas, bg=self.colors['bg_medium'])
        scrollable_frame.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )
        canvas.create_window((0, 0), window=scrollable_frame, anchor="nw", width=350)
        canvas.configure(yscrollcommand=scrollbar.set)
        canvas.pack(side="left", fill=tk.BOTH, expand=True)
        scrollbar.pack(side="right", fill=tk.Y)

        # Zone Selection Section
        self.create_section_header(scrollable_frame, "📍 ZONE SELECTION")
        zone_select_frame = tk.Frame(scrollable_frame, bg=self.colors['bg_medium'])
        zone_select_frame.pack(fill=tk.X, padx=10, pady=5)
        self.zone_var = tk.StringVar()
        self.zone_combo = ttk.Combobox(zone_select_frame, textvariable=self.zone_var,
                                       values=[], state='readonly',
                                       style='Modern.TCombobox')
        self.zone_combo.pack(fill=tk.X, pady=5)
        self.zone_combo.bind('<<ComboboxSelected>>', self.on_zone_selected)

        # Current Status Section
        self.create_section_header(scrollable_frame, "📊 CURRENT STATUS")
        status_grid = tk.Frame(scrollable_frame, bg=self.colors['bg_medium'])
        status_grid.pack(fill=tk.X, padx=10, pady=5)
        self.moisture_gauge = GaugeWidget(status_grid, "SOIL MOISTURE", 
                                          value=50, width=160, height=160)
        self.moisture_gauge.grid(row=0, column=0, padx=5, pady=5)
        temp_frame = tk.Frame(status_grid, bg=self.colors['bg_light'])
        temp_frame.grid(row=0, column=1, padx=5, pady=5, sticky='nsew')
        tk.Label(temp_frame, text="🌡️ TEMPERATURE",
                font=('Segoe UI', 9, 'bold'),
                fg=self.colors['text_secondary'],
                bg=self.colors['bg_light']).pack(pady=(10, 2))
        self.temp_value_label = tk.Label(temp_frame, text="25.0°C",
                                         font=('Consolas', 20, 'bold'),
                                         fg=self.colors['accent_orange'],
                                         bg=self.colors['bg_light'])
        self.temp_value_label.pack()
        tk.Label(temp_frame, text="Air Humidity: 60%",
                font=('Segoe UI', 9),
                fg=self.colors['text_secondary'],
                bg=self.colors['bg_light']).pack(pady=(5, 10))

        # Valve Status Section
        self.create_section_header(scrollable_frame, "🔧 VALVE CONTROL")
        valve_frame = tk.Frame(scrollable_frame, bg=self.colors['bg_medium'])
        valve_frame.pack(fill=tk.X, padx=10, pady=5)
        self.valve_indicator = StatusIndicator(valve_frame, "VALVE STATE", 
                                               width=150, height=40)
        self.valve_indicator.pack(pady=5)
        btn_frame = tk.Frame(valve_frame, bg=self.colors['bg_medium'])
        btn_frame.pack(fill=tk.X, pady=10)
        self.start_btn = self.create_modern_button(btn_frame, "▶ START IRRIGATION",
                                                   self.manual_start_irrigation,
                                                   self.colors['success'], '#16a34a')
        self.start_btn.pack(side=tk.LEFT, padx=2, expand=True, fill=tk.X)
        self.stop_btn = self.create_modern_button(btn_frame, "⏹ STOP",
                                                  self.manual_stop_irrigation,
                                                  self.colors['error'], '#dc2626')
        self.stop_btn.pack(side=tk.LEFT, padx=2, expand=True, fill=tk.X)
        dur_frame = tk.Frame(valve_frame, bg=self.colors['bg_medium'])
        dur_frame.pack(fill=tk.X, pady=5)
        tk.Label(dur_frame, text="Duration (sec):",
                fg=self.colors['text_secondary'],
                bg=self.colors['bg_medium'],
                font=('Segoe UI', 9)).pack(side=tk.LEFT)
        self.duration_var = tk.StringVar(value="60")
        duration_spin = ttk.Spinbox(dur_frame, from_=10, to=600,
                                    textvariable=self.duration_var,
                                    style='Modern.TSpinbox')
        duration_spin.pack(side=tk.RIGHT, fill=tk.X, expand=True)

        # Threshold Settings Section
        self.create_section_header(scrollable_frame, "⚙️ THRESHOLD SETTINGS")
        thresh_frame = tk.Frame(scrollable_frame, bg=self.colors['bg_medium'])
        thresh_frame.pack(fill=tk.X, padx=10, pady=5)
        lower_frame = tk.Frame(thresh_frame, bg=self.colors['bg_medium'])
        lower_frame.pack(fill=tk.X, pady=3)
        tk.Label(lower_frame, text="Lower Limit (%):",
                fg=self.colors['text_secondary'],
                bg=self.colors['bg_medium'],
                font=('Segoe UI', 9),
                width=15, anchor='w').pack(side=tk.LEFT)
        self.lower_thresh_var = tk.StringVar(value="30")
        lower_entry = ttk.Entry(lower_frame, textvariable=self.lower_thresh_var,
                               style='Modern.TEntry')
        lower_entry.pack(side=tk.RIGHT, fill=tk.X, expand=True)
        upper_frame = tk.Frame(thresh_frame, bg=self.colors['bg_medium'])
        upper_frame.pack(fill=tk.X, pady=3)
        tk.Label(upper_frame, text="Upper Limit (%):",
                fg=self.colors['text_secondary'],
                bg=self.colors['bg_medium'],
                font=('Segoe UI', 9),
                width=15, anchor='w').pack(side=tk.LEFT)
        self.upper_thresh_var = tk.StringVar(value="50")
        upper_entry = ttk.Entry(upper_frame, textvariable=self.upper_thresh_var,
                               style='Modern.TEntry')
        upper_entry.pack(side=tk.RIGHT, fill=tk.X, expand=True)
        apply_btn = self.create_modern_button(thresh_frame, "✓ APPLY THRESHOLDS",
                                             self.apply_thresholds,
                                             self.colors['accent_blue'], '#0891b2')
        apply_btn.pack(fill=tk.X, pady=10)

        # Control Mode Section
        self.create_section_header(scrollable_frame, "🔄 CONTROL MODE")
        mode_frame = tk.Frame(scrollable_frame, bg=self.colors['bg_medium'])
        mode_frame.pack(fill=tk.X, padx=10, pady=5)
        self.mode_var = tk.StringVar(value="auto")
        modes = [
            ("🤖 Automatic", "auto", "AI-controlled based on thresholds"),
            ("✋ Manual", "manual", "Full manual control"),
            ("⏰ Timer", "timer", "Schedule-based irrigation")
        ]
        for text, mode, tooltip in modes:
            rb_frame = tk.Frame(mode_frame, bg=self.colors['bg_medium'])
            rb_frame.pack(fill=tk.X, pady=2)
            rb = tk.Radiobutton(rb_frame, text=text, variable=self.mode_var,
                               value=mode, command=self.on_mode_change,
                               bg=self.colors['bg_medium'],
                               fg=self.colors['text_primary'],
                               selectcolor=self.colors['bg_light'],
                               activebackground=self.colors['bg_medium'],
                               activeforeground=self.colors['accent_blue'],
                               font=('Segoe UI', 10))
            rb.pack(side=tk.LEFT)

        # Simulation Control Section
        self.create_section_header(scrollable_frame, "▶️ SIMULATION")
        sim_frame = tk.Frame(scrollable_frame, bg=self.colors['bg_medium'])
        sim_frame.pack(fill=tk.X, padx=10, pady=5)
        self.sim_btn = self.create_modern_button(sim_frame, "▶ START SIMULATION",
                                                 self.toggle_simulation,
                                                 self.colors['success'], '#16a34a')
        self.sim_btn.pack(fill=tk.X, pady=5)
        reset_btn = self.create_modern_button(sim_frame, "↻ RESET ALL DATA",
                                              self.reset_simulation,
                                              self.colors['accent_orange'], '#d97706')
        reset_btn.pack(fill=tk.X, pady=5)
        export_btn = self.create_modern_button(sim_frame, "📁 EXPORT TO EXCEL",
                                               self.export_data,
                                               self.colors['accent_purple'], '#7c3aed')
        export_btn.pack(fill=tk.X, pady=5)

    def create_section_header(self, parent, text):
        """Create a section header with styling"""
        frame = tk.Frame(parent, bg=self.colors['bg_light'], height=35)
        frame.pack(fill=tk.X, padx=10, pady=(15, 5))
        frame.pack_propagate(False)
        tk.Label(frame, text=text,
                font=('Segoe UI', 10, 'bold'),
                fg=self.colors['accent_blue'],
                bg=self.colors['bg_light']).pack(pady=8)

    def create_modern_button(self, parent, text, command, 
                            bg_color, hover_color, width=None, height=38):
        """Create a modern styled button"""
        btn = tk.Canvas(parent, height=height, highlightthickness=0,
                       bg=self.colors['bg_medium'])
        btn.pack(fill=tk.X, pady=2)
        btn.update_idletasks()
        w = btn.winfo_width() if not width else width
        h = height
        def draw(normal=True):
            btn.delete("all")
            color = bg_color if normal else hover_color
            r = 6
            btn.create_rectangle(r, 0, w-r, h-1, fill=color, outline='')
            btn.create_arc(0, 0, r*2, r*2, start=90, extent=90, fill=color, outline='')
            btn.create_arc(w-r*2, 0, w, r*2, start=0, extent=90, fill=color, outline='')
            btn.create_arc(0, h-r*2, r*2, h, start=180, extent=90, fill=color, outline='')
            btn.create_arc(w-r*2, h-r*2, w, h, start=270, extent=90, fill=color, outline='')
            btn.create_rectangle(r, 0, w-r, h, fill=color, outline='')
            btn.create_rectangle(0, r, w, h-r, fill=color, outline='')
            btn.create_text(w//2, h//2, text=text,
                          fill='white', font=('Segoe UI', 9, 'bold'))
        draw(True)
        btn.bind('<Enter>', lambda e: draw(False))
        btn.bind('<Leave>', lambda e: draw(True))
        btn.bind('<Button-1>', lambda e: command())
        btn.config(cursor='hand2')
        return btn

    def create_visualization_panel(self, parent):
        """Create the main visualization panel with charts"""
        title_bar = tk.Frame(parent, bg=self.colors['bg_light'], height=45)
        title_bar.pack(fill=tk.X)
        title_bar.pack_propagate(False)
        tk.Label(title_bar, text="📈 REAL-TIME MONITORING DASHBOARD",
                font=('Segoe UI', 12, 'bold'),
                fg=self.colors['text_primary'],
                bg=self.colors['bg_light']).pack(pady=12)
        chart_container = tk.Frame(parent, bg=self.colors['bg_dark'])
        chart_container.pack(fill=tk.BOTH, expand=True, pady=10)
        self.fig = Figure(figsize=(10, 6), dpi=100, facecolor=self.colors['bg_dark'])
        self.ax_main = self.fig.add_subplot(211)
        self.setup_chart_style(self.ax_main, "Soil Moisture Over Time", "Time", "Moisture (%)")
        self.ax_temp = self.fig.add_subplot(212)
        self.setup_chart_style(self.ax_temp, "Temperature & Environment", "Time", "Temperature (°C)")
        self.fig.tight_layout(pad=3.0)
        self.canvas = FigureCanvasTkAgg(self.fig, master=chart_container)
        self.canvas.draw()
        self.canvas.get_tk_widget().pack(fill=tk.BOTH, expand=True)
        toolbar_frame = tk.Frame(chart_container, bg=self.colors['bg_medium'])
        toolbar_frame.pack(fill=tk.X)
        toolbar = NavigationToolbar2Tk(self.canvas, toolbar_frame)
        toolbar.update()
        self.moisture_lines = {}
        self.temp_lines = {}
        self.irrigation_markers = {}

    def setup_chart_style(self, ax, title, xlabel, ylabel):
        """Setup chart styling"""
        ax.set_facecolor(self.colors['bg_medium'])
        ax.set_title(title, color=self.colors['text_primary'], fontsize=11, fontweight='bold')
        ax.set_xlabel(xlabel, color=self.colors['text_secondary'], fontsize=9)
        ax.set_ylabel(ylabel, color=self.colors['text_secondary'], fontsize=9)
        ax.tick_params(colors=self.colors['text_secondary'], labelsize=8)
        ax.grid(True, alpha=0.3, color=self.colors['border'])
        for spine in ax.spines.values():
            spine.set_color(self.colors['border'])
        ax.axhline(y=30, color=self.colors['warning'], linestyle='--', 
                  alpha=0.5, linewidth=1, label='Lower Threshold')
        ax.axhline(y=50, color=self.colors['error'], linestyle='--',
                  alpha=0.5, linewidth=1, label='Upper Threshold')

    def create_zones_panel(self, parent):
        """Create the zones management panel"""
        title_frame = tk.Frame(parent, bg=self.colors['bg_light'], height=45)
        title_frame.pack(fill=tk.X)
        title_frame.pack_propagate(False)
        tk.Label(title_frame, text="🏠 ZONES & LOGS",
                font=('Segoe UI', 12, 'bold'),
                fg=self.colors['text_primary'],
                bg=self.colors['bg_light']).pack(pady=12)
        zones_title = tk.Label(parent, text="Active Zones:",
                              font=('Segoe UI', 10, 'bold'),
                              fg=self.colors['text_secondary'],
                              bg=self.colors['bg_medium'])
        zones_title.pack(anchor='w', padx=10, pady=(10, 5))
        list_frame = tk.Frame(parent, bg=self.colors['bg_dark'])
        list_frame.pack(fill=tk.X, padx=10, pady=5)
        self.zones_listbox = tk.Listbox(list_frame, 
                                        bg=self.colors['bg_dark'],
                                        fg=self.colors['text_primary'],
                                        selectbackground=self.colors['accent_blue'],
                                        selectforeground=self.colors['bg_dark'],
                                        font=('Consolas', 10),
                                        height=6,
                                        relief='flat',
                                        highlightthickness=1,
                                        highlightcolor=self.colors['border'])
        self.zones_listbox.pack(fill=tk.X)
        self.zones_listbox.bind('<<ListboxSelect>>', self.on_zone_listbox_select)
        zone_btn_frame = tk.Frame(parent, bg=self.colors['bg_medium'])
        zone_btn_frame.pack(fill=tk.X, padx=10, pady=5)
        add_zone_btn = self.create_modern_button(zone_btn_frame, "+ ADD ZONE",
                                                 self.add_zone_dialog,
                                                 self.colors['success'], '#16a34a',
                                                 height=32)
        add_zone_btn.pack(side=tk.LEFT, expand=True, fill=tk.X, padx=2)
        remove_zone_btn = self.create_modern_button(zone_btn_frame, "- REMOVE",
                                                    self.remove_selected_zone,
                                                    self.colors['error'], '#dc2626',
                                                    height=32)
        remove_zone_btn.pack(side=tk.LEFT, expand=True, fill=tk.X, padx=2)
        log_title = tk.Label(parent, text="Recent Events:",
                            font=('Segoe UI', 10, 'bold'),
                            fg=self.colors['text_secondary'],
                            bg=self.colors['bg_medium'])
        log_title.pack(anchor='w', padx=10, pady=(15, 5))
        log_frame = tk.Frame(parent, bg=self.colors['bg_dark'])
        log_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)
        self.log_text = tk.Text(log_frame, 
                               bg=self.colors['bg_dark'],
                               fg=self.colors['text_primary'],
                               font=('Consolas', 9),
                               height=12,
                               wrap=tk.WORD,
                               relief='flat',
                               highlightthickness=1,
                               highlightcolor=self.colors['border'])
        log_scrollbar = ttk.Scrollbar(log_frame, orient="vertical", 
                                      command=self.log_text.yview)
        self.log_text.configure(yscrollcommand=log_scrollbar.set)
        self.log_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        log_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        self.log_text.tag_configure('info', foreground=self.colors['accent_blue'])
        self.log_text.tag_configure('success', foreground=self.colors['success'])
        self.log_text.tag_configure('warning', foreground=self.colors['warning'])
        self.log_text.tag_configure('error', foreground=self.colors['error'])
        self.log_text.tag_configure('irrigation', foreground=self.colors['accent_purple'])

    def create_default_zones(self):
        """Create default greenhouse zones"""
        default_zones = [
            ("Greenhouse Alpha", "Loam", "Tomato"),
            ("Greenhouse Beta", "Clay", "Cucumber"),
            ("Greenhouse Gamma", "Sandy", "Lettuce"),
        ]
        for name, soil, crop in default_zones:
            zone = GreenhouseZone(name, soil, crop)
            self.zones.append(zone)
        self.update_zones_ui()
        if self.zones:
            self.select_zone(self.zones[0])
        self.log_event("System initialized with " + str(len(self.zones)) + " zones", "info")

    def update_zones_ui(self):
        """Update all zone-related UI elements"""
        zone_names = [z.name for z in self.zones]
        self.zone_combo['values'] = zone_names
        if zone_names and not self.zone_var.get():
            self.zone_var.set(zone_names[0])
        self.zones_listbox.delete(0, tk.END)
        for i, zone in enumerate(self.zones):
            status = "💧" if zone.irrigation_active else "🌿"
            fault = " ⚠️" if (zone.valve_fault or zone.sensor_fault) else ""
            self.zones_listbox.insert(tk.END, f"{status} {zone.name}{fault}")

    def select_zone(self, zone):
        """Select a zone and update displays"""
        self.selected_zone = zone
        if zone:
            self.zone_var.set(zone.name)
            self.lower_thresh_var.set(str(zone.lower_threshold))
            self.upper_thresh_var.set(str(zone.upper_threshold))
            self.mode_var.set(zone.control_mode)
            self.duration_var.set(str(int(zone.max_irrigation_time)))

    def on_zone_selected(self, event=None):
        """Handle zone selection from combobox"""
        name = self.zone_var.get()
        for zone in self.zones:
            if zone.name == name:
                self.select_zone(zone)
                break

    def on_zone_listbox_select(self, event=None):
        """Handle zone selection from listbox"""
        selection = self.zones_listbox.curselection()
        if selection:
            idx = selection[0]
            if idx < len(self.zones):
                self.select_zone(self.zones[idx])

    def on_speed_change(self, event=None):
        """Handle simulation speed change"""
        speed_str = self.speed_var.get().replace('x', '')
        self.simulation_speed = float(speed_str)
        self.log_event(f"Simulation speed changed to {speed_str}x", "info")

    def on_mode_change(self):
        """Handle control mode change"""
        if self.selected_zone:
            old_mode = self.selected_zone.control_mode
            self.selected_zone.control_mode = self.mode_var.get()
            self.log_event(f"{self.selected_zone.name}: Mode changed from {old_mode} to {self.mode_var.get()}", "info")
            self.exporter.add_system_event("MODE_CHANGE", self.selected_zone.name,
                                          f"Control mode: {self.mode_var.get()}", "INFO")

    def apply_thresholds(self):
        """Apply threshold settings to selected zone"""
        if self.selected_zone:
            try:
                lower = float(self.lower_thresh_var.get())
                upper = float(self.upper_thresh_var.get())
                if lower >= upper:
                    messagebox.showwarning("Invalid Thresholds",
                                          "Lower threshold must be less than upper threshold!")
                    return
                self.selected_zone.lower_threshold = lower
                self.selected_zone.upper_threshold = upper
                self.ax_main.clear()
                self.setup_chart_style(self.ax_main, "Soil Moisture Over Time", "Time", "Moisture (%)")
                self.ax_main.axhline(y=lower, color=self.colors['warning'], 
                                     linestyle='--', alpha=0.7, linewidth=1.5)
                self.ax_main.axhline(y=upper, color=self.colors['error'],
                                     linestyle='--', alpha=0.7, linewidth=1.5)
                self.log_event(f"{self.selected_zone.name}: Thresholds updated ({lower}%-{upper}%)", "success")
                self.exporter.add_system_event("THRESHOLD_UPDATE", self.selected_zone.name,
                                              f"Lower: {lower}%, Upper: {upper}%", "INFO")
            except ValueError:
                messagebox.showerror("Error", "Please enter valid numbers for thresholds!")

    def manual_start_irrigation(self):
        """Manually start irrigation for selected zone"""
        if self.selected_zone:
            try:
                duration = int(self.duration_var.get())
                if self.selected_zone.start_irrigation(duration):
                    self.log_event(f"{self.selected_zone.name}: Manual irrigation started ({duration}s)", "irrigation")
                    self.exporter.add_system_event("IRRIGATION_START", self.selected_zone.name,
                                                  f"Manual start, duration: {duration}s", "INFO")
                self.update_zones_ui()
            except ValueError:
                messagebox.showerror("Error", "Please enter a valid duration!")

    def manual_stop_irrigation(self):
        """Manually stop irrigation for selected zone"""
        if self.selected_zone:
            if self.selected_zone.irrigation_active:
                self.selected_zone.stop_irrigation()
                self.log_event(f"{self.selected_zone.name}: Irrigation stopped manually", "warning")
                self.exporter.add_system_event("IRRIGATION_STOP", self.selected_zone.name,
                                              "Manual stop", "WARNING")
    def manual_stop_irrigation(self):
        """Manually stop irrigation for selected zone"""
        if self.selected_zone:
            if self.selected_zone.irrigation_active:
                self.selected_zone.stop_irrigation()
                self.log_event(f"{self.selected_zone.name}: Irrigation stopped manually", "warning")
                self.exporter.add_system_event("IRRIGATION_STOP", self.selected_zone.name,
                                              "Manual stop", "WARNING")
                self.update_zones_ui()

    def toggle_simulation(self):
        """Toggle simulation running state"""
        self.running = not self.running
        if self.running:
            self.running_indicator.set_state(True)
            self.log_event("Simulation STARTED", "success")
            self.last_update = time.time()
            self.sim_btn.text = "⏸ PAUSE SIMULATION"
        else:
            self.running_indicator.set_state(False)
            self.log_event("Simulation PAUSED", "warning")
            self.sim_btn.text = "▶ START SIMULATION"

    def reset_simulation(self):
        """Reset all simulation data"""
        if messagebox.askyesno("Confirm Reset", "Reset all zones and data? This cannot be undone."):
            for zone in self.zones:
                zone.moisture = random.uniform(40, 60)
                zone.irrigation_events.clear()
                zone.time_history.clear()
                zone.moisture_history.clear()
                zone.temp_history.clear()
                zone.irrigation_active = False
                zone.valve_state = False
            self.log_event("All data RESET", "error")
            self.update_charts()

    def export_data(self):
        """Export data to Excel"""
        try:
            self.exporter.add_zone_status(self.zones)
            messagebox.showinfo("Export Successful",
                              f"Data exported successfully!\n\nFolder:\n{self.exporter.data_folder}")
            self.log_event("Data exported to Excel file", "success")
        except Exception as e:
            messagebox.showerror("Export Error", f"Failed to export:\n{str(e)}")

    def add_zone_dialog(self):
        """Show dialog to add a new zone"""
        dialog = tk.Toplevel(self.root)
        dialog.title("Add New Zone")
        dialog.geometry("400x350")
        dialog.configure(bg=self.colors['bg_medium'])
        dialog.transient(self.root)
        dialog.grab_set()
        dialog.geometry("+%d+%d" % (self.root.winfo_rootx() + 250, self.root.winfo_rooty() + 150))

        frame = tk.Frame(dialog, bg=self.colors['bg_medium'], padx=20, pady=20)
        frame.pack(fill=tk.BOTH, expand=True)

        tk.Label(frame, text="➕ ADD NEW ZONE",
                font=('Segoe UI', 14, 'bold'),
                fg=self.colors['accent_blue'],
                bg=self.colors['bg_medium']).pack(pady=(0, 20))

        name_var = tk.StringVar(value=f"Zone {len(self.zones) + 1}")
        soil_var = tk.StringVar(value="Loam")
        crop_var = tk.StringVar(value="Tomato")

        tk.Label(frame, text="Zone Name:", fg=self.colors['text_secondary'], bg=self.colors['bg_medium']).pack(anchor="w")
        ttk.Entry(frame, textvariable=name_var, style="Modern.TEntry").pack(fill=tk.X, pady=5)

        tk.Label(frame, text="Soil Type:", fg=self.colors['text_secondary'], bg=self.colors['bg_medium']).pack(anchor="w", pady=(10,0))
        ttk.Combobox(frame, textvariable=soil_var, values=['Sandy','Loam','Clay'],
                     state="readonly", style="Modern.TCombobox").pack(fill=tk.X, pady=5)

        tk.Label(frame, text="Crop Type:", fg=self.colors['text_secondary'], bg=self.colors['bg_medium']).pack(anchor="w", pady=(10,0))
        ttk.Combobox(frame, textvariable=crop_var, values=['Tomato','Cucumber','Lettuce','Pepper'],
                     state="readonly", style="Modern.TCombobox").pack(fill=tk.X, pady=5)

        btn_frame = tk.Frame(frame, bg=self.colors['bg_medium'])
        btn_frame.pack(fill=tk.X, pady=(20,0))

        def create_zone():
            name = name_var.get().strip()
            if not name:
                messagebox.showwarning("Warning","Please input zone name!")
                return
            for z in self.zones:
                if z.name == name:
                    messagebox.showwarning("Warning","Zone name already exists!")
                    return
            new_zone = GreenhouseZone(name, soil_var.get(), crop_var.get())
            self.zones.append(new_zone)
            self.update_zones_ui()
            self.select_zone(new_zone)
            self.log_event(f"New zone added: {name}","success")
            self.exporter.add_system_event("ZONE_ADDED",name,"Soil:"+soil_var.get()+", Crop:"+crop_var.get(),"INFO")
            dialog.destroy()

        self.create_modern_button(btn_frame,"CREATE ZONE",create_zone,self.colors['success'],'#16a34a',height=35).pack(side=tk.LEFT,expand=True,fill=tk.X,padx=3)
        self.create_modern_button(btn_frame,"CANCEL",dialog.destroy,self.colors['text_secondary'],'#4b5563',height=35).pack(side=tk.LEFT,expand=True,fill=tk.X,padx=3)

    def remove_selected_zone(self):
        """Remove selected zone"""
        if not self.selected_zone:
            messagebox.showwarning("Tip","Please select a zone first!")
            return
        if len(self.zones) <= 1:
            messagebox.showwarning("Warning","Cannot delete the last zone!")
            return
        if messagebox.askyesno("Confirm",f"Delete zone 「{self.selected_zone.name}」?"):
            del_name = self.selected_zone.name
            self.zones.remove(self.selected_zone)
            self.selected_zone = None
            self.update_zones_ui()
            if self.zones:
                self.select_zone(self.zones[0])
            self.log_event(f"Zone deleted: {del_name}","warning")
            self.exporter.add_system_event("ZONE_REMOVED",del_name,"User deleted zone","WARNING")

    def check_auto_control(self, zone):
        """Auto irrigation logic"""
        if zone.control_mode != "auto" or zone.irrigation_active:
            return
        if zone.moisture < zone.lower_threshold:
            if zone.start_irrigation():
                self.log_event(f"{zone.name} → Auto irrigation start (low moisture)","irrigation")
                self.exporter.add_system_event("AUTO_IRRIGATE",zone.name,f"Moisture below threshold: {zone.moisture:.1f}%","INFO")

    def process_irrigation_completion(self, zone):
        """Finish irrigation & save record"""
        if zone.irrigation_events:
            latest = zone.irrigation_events[-1]
            if not latest.get("processed",False):
                latest["processed"] = True
                self.exporter.add_irrigation_record(zone,latest,"Automatic")
                diff = latest["moisture_after"] - latest["moisture_before"]
                self.log_event(
                    f"{zone.name} Irrigation Finished\n"
                    f"Time: {latest['duration']:.1f}s | "
                    f"{latest['moisture_before']:.1f}% → {latest['moisture_after']:.1f}% | +{diff:.1f}%",
                    "success"
                )

    def show_irrigation_curve(self, zone, event_data):
        """Popup irrigation curve"""
        popup = tk.Toplevel(self.root)
        popup.title(f"Irrigation Report - {zone.name}")
        popup.geometry("600x450")
        popup.configure(bg=self.colors['bg_dark'])
        popup.transient(self.root)
        popup.geometry("+%d+%d" % (self.root.winfo_rootx()+200, self.root.winfo_rooty()+100))

        title_frame = tk.Frame(popup,bg=self.colors['bg_medium'],height=50)
        title_frame.pack(fill=tk.X)
        title_frame.pack_propagate(False)
        tk.Label(title_frame,text=f"📊 Irrigation Analysis - {zone.name}",
                 font=('Segoe UI',12,'bold'),fg=self.colors['accent_green'],bg=self.colors['bg_medium']).pack(pady=12)

        fig = Figure(figsize=(6,3.5),dpi=100,facecolor=self.colors['bg_dark'])
        ax = fig.add_subplot(111)
        ax.set_facecolor(self.colors['bg_medium'])

        history_len = len(zone.moisture_history)
        recent_moist = list(zone.moisture_history)[-50:] if history_len>50 else list(zone.moisture_history)
        recent_t = list(range(len(recent_moist)))

        ax.plot(recent_t, recent_moist, color=self.colors['accent_blue'],linewidth=2,label="Soil Moisture")
        ax.axhline(y=zone.lower_threshold,color=self.colors['warning'],linestyle="--",alpha=0.7,label=f"Low {zone.lower_threshold}%")
        ax.axhline(y=zone.upper_threshold,color=self.colors['error'],linestyle="--",alpha=0.7,label=f"High {zone.upper_threshold}%")

        ax.set_xlabel("Time Step",color=self.colors['text_secondary'],fontsize=9)
        ax.set_ylabel("Moisture %",color=self.colors['text_secondary'],fontsize=9)
        ax.set_title("Moisture Change Curve",color=self.colors['text_primary'],fontsize=11,weight="bold")
        ax.legend(fontsize=8,facecolor=self.colors['bg_medium'],labelcolor=self.colors['text_primary'])
        ax.grid(True,alpha=0.3,color=self.colors['border'])

        canvas = FigureCanvasTkAgg(fig,master=popup)
        canvas.draw()
        canvas.get_tk_widget().pack(fill=tk.BOTH,expand=True,padx=10,pady=10)

        # 数据统计栏
        stat_frame = tk.Frame(popup,bg=self.colors['bg_medium'])
        stat_frame.pack(fill=tk.X,padx=10,pady=5)
        data_list = [
            ("Duration",f"{event_data['duration']:.1f}s"),
            ("Before",f"{event_data['moisture_before']:.1f}%"),
            ("After",f"{event_data['moisture_after']:.1f}%"),
            ("Change",f"+{event_data['moisture_after']-event_data['moisture_before']:.1f}%")
        ]
        for lab,txt in data_list:
            box = tk.Frame(stat_frame,bg=self.colors['bg_light'])
            box.pack(side=tk.LEFT,expand=True,fill=tk.X,padx=2)
            tk.Label(box,text=lab,fg=self.colors['text_secondary'],bg=self.colors['bg_light'],font=('Segoe UI',8)).pack()
            tk.Label(box,text=txt,fg=self.colors['accent_green'],bg=self.colors['bg_light'],font=('Consolas',11,'bold')).pack()

        self.create_modern_button(popup,"CLOSE",popup.destroy,self.colors['accent_blue'],'#0891b2',height=35).pack(pady=10)

    def update_charts(self):
        """Refresh all charts"""
        self.ax_main.clear()
        self.setup_chart_style(self.ax_main,"Soil Moisture Over Time","Time","Moisture (%)")
        if self.selected_zone:
            self.ax_main.axhline(y=self.selected_zone.lower_threshold,color=self.colors['warning'],linestyle="--",alpha=0.7)
            self.ax_main.axhline(y=self.selected_zone.upper_threshold,color=self.colors['error'],linestyle="--",alpha=0.7)

        color_list = [self.colors['accent_blue'],self.colors['accent_green'],self.colors['accent_orange'],self.colors['accent_purple']]
        for idx,zone in enumerate(self.zones):
            if len(zone.moisture_history)>5:
                x = list(range(len(zone.moisture_history)))
                y = list(zone.moisture_history)
                self.ax_main.plot(x,y,color=color_list[idx%len(color_list)],linewidth=1.4,label=zone.name)
        self.ax_main.legend(fontsize=7,loc="upper right",facecolor=self.colors['bg_medium'],labelcolor=self.colors['text_primary'])

        self.ax_temp.clear()
        self.setup_chart_style(self.ax_temp,"Environment Parameters","Time","Temperature (°C)")
        for idx,zone in enumerate(self.zones[:2]):
            if len(zone.temp_history)>5:
                x = list(range(len(zone.temp_history)))
                y = list(zone.temp_history)
                self.ax_temp.plot(x,y,color=color_list[idx],linewidth=1.3,label=f"{zone.name} Temp")
        self.ax_temp.legend(fontsize=7,loc="upper right",facecolor=self.colors['bg_medium'],labelcolor=self.colors['text_primary'])
        self.fig.tight_layout(pad=2.5)
        self.canvas.draw_idle()

    def update_status_displays(self):
        """Refresh right-side data display"""
        if self.selected_zone:
            z = self.selected_zone
            self.moisture_gauge.set_value(z.moisture)
            self.temp_value_label.config(text=f"{z.temperature:.1f}°C")

            if z.valve_fault:
                self.valve_indicator.set_state(True,"fault")
            elif z.irrigation_active:
                self.valve_indicator.set_state(True,"normal")
            else:
                self.valve_indicator.set_state(False,"normal")

    def log_event(self,message,level="info"):
        """Write log"""
        t = datetime.now().strftime("%H:%M:%S")
        self.log_text.insert(tk.END,f"[{t}] ",level)
        self.log_text.insert(tk.END,f"{message}\n",level)
        self.log_text.see(tk.END)
        if int(self.log_text.index("end-1c").split(".")[0])>300:
            self.log_text.delete("1.0","100.0")

    def update_simulation(self):
        """Core simulation loop"""
        if self.running:
            now_time = time.time()
            dt = now_time - self.last_update
            self.last_update = now_time

            for zone in self.zones:
                zone.update(dt,self.simulation_speed)
                self.check_auto_control(zone)
                self.process_irrigation_completion(zone)

            self.update_status_displays()

            if hasattr(self,"_cnt"):
                self._cnt += 1
            else:
                self._cnt = 0
            if self._cnt % 6 == 0:
                self.update_charts()
                self.update_zones_ui()

        self.root.after(self.update_interval,self.update_simulation)

def main():
    root = tk.Tk()
    app = IrrigationSystemApp(root)
    def close_event():
        try:
            app.exporter.add_zone_status(app.zones)
        except:
            pass
        root.destroy()
    root.protocol("WM_DELETE_WINDOW",close_event)
    root.mainloop()

if __name__ == "__main__":
    main()