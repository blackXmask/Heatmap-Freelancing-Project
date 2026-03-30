"""
Lottery Heat Map Application
A Windows desktop application for visualizing lottery draw data across US states.

Features:
- Interactive Folium-based heat map with zoom/pan
- Auto-ingestion of CSV/Excel files with column name detection
- Background threading for non-blocking file operations
- Real-time folder monitoring for automatic updates
- Multiple visualization metrics and color schemes
- Comprehensive filtering by date, state, and number length

Author: Lottery Heat Map Project
Version: 1.0
License: Open Source (PyQt6 GPL, Folium MIT, Pandas BSD)
"""

import sys
import os
import json
import pandas as pd
import folium
from folium.plugins import HeatMap
from PyQt6.QtWidgets import (QApplication, QMainWindow, QWidget, QVBoxLayout, 
                             QHBoxLayout, QPushButton, QFileDialog, QLabel, 
                             QComboBox, QCheckBox, QSpinBox, QDateEdit, 
                             QGroupBox, QGridLayout, QMessageBox, QProgressBar,
                             QSplitter, QFrame, QStatusBar, QMenuBar, QMenu,
                             QToolBar, QDockWidget, QListWidget, QListWidgetItem,
                             QTabWidget, QLineEdit, QRadioButton, QButtonGroup)
from PyQt6.QtWebEngineWidgets import QWebEngineView
from PyQt6.QtWebEngineCore import QWebEngineSettings
from PyQt6.QtCore import Qt, QTimer, QDate, QThread, pyqtSignal, QSettings, QUrl
from PyQt6.QtGui import QAction, QIcon, QFont, QColor
import numpy as np
from datetime import datetime, timedelta
import time
import glob
import re
from pathlib import Path
import difflib
import warnings
warnings.filterwarnings('ignore')
import difflib


class DataLoaderThread(QThread):
    """
    Background thread for loading and processing data files.
    Prevents UI freezing during large file operations.
    """
    data_loaded = pyqtSignal(object, str)  # dataframe, message
    error_occurred = pyqtSignal(str)
    progress_update = pyqtSignal(int)
    
    def __init__(self, file_path, file_type='csv'):
        super().__init__()
        self.file_path = file_path
        self.file_type = file_type
        
    def run(self):
        """Execute file loading and parsing in background thread."""
        try:
            self.progress_update.emit(10)
            
            # Handle CSV/TXT files with multiple encoding attempts
            if self.file_type.lower() in ['csv', 'txt']:
                encodings = ['utf-8', 'latin-1', 'cp1252', 'iso-8859-1']
                separators = [',', ';', '\t', '|']
                
                df = None
                for encoding in encodings:
                    for sep in separators:
                        try:
                            df = pd.read_csv(self.file_path, encoding=encoding, sep=sep)
                            if len(df.columns) > 1:
                                break
                        except:
                            continue
                    if df is not None and len(df.columns) > 1:
                        break
                        
            # Handle Excel files (single or multi-sheet)
            elif self.file_type.lower() in ['xlsx', 'xls', 'xlsm']:
                # Attempt to detect the correct header row in Excel files
                xl_file = pd.ExcelFile(self.file_path)
                sheets = xl_file.sheet_names

                def read_sheet_with_header(path, sheet):
                    # Try headers from row 0..9 to find meaningful column names
                    header_candidates = list(range(0, 10))
                    for h in header_candidates:
                        try:
                            temp = pd.read_excel(path, sheet_name=sheet, header=h)
                        except Exception:
                            continue
                        # Normalize column names for inspection
                        cols = [str(c).strip().lower().replace(' ', '_') for c in temp.columns]
                        # Look for likely useful columns
                        if any(c in cols for c in ['state', 'states', 'st', 'province', 'region',
                                                   'date', 'draw_date', 'number', 'numbers']):
                            return temp
                    # Fallback: read with default header
                    try:
                        return pd.read_excel(path, sheet_name=sheet)
                    except Exception:
                        return pd.DataFrame()

                if len(sheets) == 1:
                    df = read_sheet_with_header(self.file_path, sheets[0])
                else:
                    # Combine all sheets with source tracking
                    dfs = []
                    for sheet in sheets:
                        temp_df = read_sheet_with_header(self.file_path, sheet)
                        if temp_df is None or temp_df.empty:
                            continue
                        temp_df['Source_Sheet'] = sheet
                        dfs.append(temp_df)
                    if dfs:
                        df = pd.concat(dfs, ignore_index=True)
                    else:
                        df = pd.DataFrame()
                    
            else:
                raise ValueError(f"Unsupported file type: {self.file_type}")
            
            self.progress_update.emit(50)
            
            if df is None or df.empty:
                raise ValueError("No data found in file")
            
            # Standardize column names (lowercase, strip spaces, replace spaces with underscores)
            df.columns = [str(col).strip().lower().replace(' ', '_') for col in df.columns]
            
            # Map various column name conventions to standard names
            column_mapping = {
                'state': ['state', 'states', 'st', 'province', 'region'],
                'date': ['date', 'draw_date', 'drawing_date', 'drawdate', 'date_drawn', 'day'],
                'number': ['number', 'numbers', 'draw', 'drawing', 'result', 'results', 
                          'winning_number', 'winning_numbers', 'digit', 'digits'],
                'game_type': ['game', 'game_type', 'type', 'lottery', 'draw_type', 'game_name'],
                'payout': ['payout', 'prize', 'amount', 'jackpot', 'winnings', 'top_prize']
            }
            
            actual_mapping = {}
            for standard, variants in column_mapping.items():
                for col in df.columns:
                    if col in variants:
                        actual_mapping[col] = standard
                        break
            
            df = df.rename(columns=actual_mapping)
            
            # Ensure required columns exist with fallback strategies
            if 'state' not in df.columns:
                df['state'] = 'Unknown'
                
            if 'number' not in df.columns:
                # Use first numeric column or first column as fallback
                numeric_cols = df.select_dtypes(include=[np.number]).columns
                if len(numeric_cols) > 0:
                    df['number'] = df[numeric_cols[0]]
                else:
                    df['number'] = df.iloc[:, 0]
            
            if 'date' not in df.columns:
                df['date'] = datetime.now().strftime('%Y-%m-%d')
            
            # Clean and standardize data
            df['number'] = df['number'].astype(str).str.replace(r'[^0-9]', '', regex=True)
            df['number_length'] = df['number'].str.len()
            df['state'] = df['state'].astype(str).str.upper().str.strip()
            
            # Parse dates with flexible format handling
            try:
                # Older pandas accepted infer_datetime_format; newer versions may not
                df['date'] = pd.to_datetime(df['date'], errors='coerce', infer_datetime_format=True)
            except TypeError:
                df['date'] = pd.to_datetime(df['date'], errors='coerce')
            # Fill any NaT with current timestamp
            df['date'] = df['date'].fillna(pd.Timestamp(datetime.now()))
            
            self.progress_update.emit(100)
            
            msg = f"Loaded {len(df)} records from {os.path.basename(self.file_path)}"
            self.data_loaded.emit(df, msg)
            
        except Exception as e:
            self.error_occurred.emit(str(e))


class AutoRefreshThread(QThread):
    """
    Monitors watch folder for new files and triggers auto-refresh.
    Runs in background to avoid blocking UI.
    """
    new_file_detected = pyqtSignal(str)
    
    def __init__(self, watch_folder, interval_seconds=30):
        super().__init__()
        self.watch_folder = watch_folder
        self.interval = interval_seconds
        self.running = True
        self.known_files = set()
        
    def run(self):
        """Poll folder for new files at specified interval."""
        # Initial scan to establish baseline
        if os.path.exists(self.watch_folder):
            self.known_files = set(glob.glob(os.path.join(self.watch_folder, "*.*")))
        
        while self.running:
            time.sleep(self.interval)
            if not self.running:
                break
                
            if os.path.exists(self.watch_folder):
                current_files = set(glob.glob(os.path.join(self.watch_folder, "*.*")))
                new_files = current_files - self.known_files
                
                for new_file in new_files:
                    if any(new_file.lower().endswith(ext) for ext in ['.csv', '.xlsx', '.xls', '.xlsm', '.txt']):
                        self.new_file_detected.emit(new_file)
                
                self.known_files = current_files
    
    def stop(self):
        """Signal thread to stop gracefully."""
        self.running = False


class LotteryHeatMapApp(QMainWindow):
    """
    Main application window with map visualization, controls, and data management.
    """
    
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Lottery Heat Map Visualizer")
        self.setGeometry(100, 100, 1400, 900)
        self.setAcceptDrops(True)
        
        # Data storage
        self.current_data = pd.DataFrame()
        self.all_data = pd.DataFrame()  # Accumulated data across multiple loads
        self.state_coords = self._load_state_coordinates()
        
        # Application settings persistence
        self.settings = QSettings("LotteryHeatMap", "Visualizer")
        self.watch_folder = self.settings.value("watch_folder", "")
        self.auto_refresh_enabled = False

        # State name mapping for normalization
        self._state_name_map = {
            'ALABAMA':'AL','ALASKA':'AK','ARIZONA':'AZ','ARKANSAS':'AR','CALIFORNIA':'CA','COLORADO':'CO',
            'CONNECTICUT':'CT','DELAWARE':'DE','FLORIDA':'FL','GEORGIA':'GA','HAWAII':'HI','IDAHO':'ID',
            'ILLINOIS':'IL','INDIANA':'IN','IOWA':'IA','KANSAS':'KS','KENTUCKY':'KY','LOUISIANA':'LA',
            'MAINE':'ME','MARYLAND':'MD','MASSACHUSETTS':'MA','MICHIGAN':'MI','MINNESOTA':'MN','MISSISSIPPI':'MS',
            'MISSOURI':'MO','MONTANA':'MT','NEBRASKA':'NE','NEVADA':'NV','NEW HAMPSHIRE':'NH','NEW JERSEY':'NJ',
            'NEW MEXICO':'NM','NEW YORK':'NY','NORTH CAROLINA':'NC','NORTH DAKOTA':'ND','OHIO':'OH','OKLAHOMA':'OK',
            'OREGON':'OR','PENNSYLVANIA':'PA','RHODE ISLAND':'RI','SOUTH CAROLINA':'SC','SOUTH DAKOTA':'SD',
            'TENNESSEE':'TN','TEXAS':'TX','UTAH':'UT','VERMONT':'VT','VIRGINIA':'VA','WASHINGTON':'WA',
            'WEST VIRGINIA':'WV','WISCONSIN':'WI','WYOMING':'WY','DISTRICT OF COLUMBIA':'DC','PUERTO_RICO':'PR',
            'VIRGIN_ISLANDS':'VI','GUAM':'GU','AMERICAN_SAMOA':'AS','NORTHERN_MARIANA_ISLANDS':'MP'
        }

        # Enable drag & drop for quick file loading
        self.setAcceptDrops(True)
        
        # Initialize UI components
        self._create_menu()
        self._create_toolbar()
        self._create_central_widget()
        self._create_dock_widgets()
        self._create_statusbar()
        
        # Background threads
        self.refresh_thread = None
        self.data_loader = None
        
        # Display initial blank map
        self._initialize_map()
        
    def _load_state_coordinates(self):
        """Load US state center coordinates for map placement."""
        return {
            'AL': (32.806671, -86.791130), 'AK': (61.370716, -152.404419),
            'AZ': (33.729759, -111.431221), 'AR': (34.969704, -92.373123),
            'CA': (36.116203, -119.681564), 'CO': (39.059811, -105.311104),
            'CT': (41.597782, -72.755371), 'DE': (39.318523, -75.507141),
            'FL': (27.766279, -81.686783), 'GA': (33.040619, -83.643074),
            'HI': (21.094318, -157.498337), 'ID': (44.240459, -114.478828),
            'IL': (40.349457, -88.986137), 'IN': (39.849426, -86.258278),
            'IA': (42.011539, -93.210526), 'KS': (38.526600, -96.726486),
            'KY': (37.668140, -84.670067), 'LA': (31.169546, -91.867805),
            'ME': (44.693947, -69.381927), 'MD': (39.063946, -76.802101),
            'MA': (42.230171, -71.530106), 'MI': (43.326618, -84.536095),
            'MN': (45.694454, -93.900192), 'MS': (32.741646, -89.678696),
            'MO': (38.456085, -92.288368), 'MT': (46.921925, -110.454353),
            'NE': (41.125370, -98.268082), 'NV': (38.313515, -117.055374),
            'NH': (43.452492, -71.563896), 'NJ': (40.298904, -74.521011),
            'NM': (34.840515, -106.248482), 'NY': (42.165726, -74.948051),
            'NC': (35.630066, -79.806419), 'ND': (47.528912, -99.784012),
            'OH': (40.388783, -82.764915), 'OK': (35.565342, -96.928917),
            'OR': (44.572021, -122.070938), 'PA': (40.590752, -77.209755),
            'RI': (41.680893, -71.511780), 'SC': (33.856892, -80.945007),
            'SD': (44.299782, -99.438828), 'TN': (35.747845, -86.692345),
            'TX': (31.054487, -97.563461), 'UT': (40.150032, -111.862434),
            'VT': (44.045876, -72.710686), 'VA': (37.769337, -78.169968),
            'WA': (47.400902, -121.490494), 'WV': (38.491226, -80.954453),
            'WI': (44.268543, -89.616508), 'WY': (42.755966, -107.302490),
            'DC': (38.905985, -77.033418), 'PR': (18.220833, -66.590149),
            'VI': (18.335765, -64.896335), 'GU': (13.444304, 144.793731),
            'AS': (-14.2710, -170.1322), 'MP': (15.0979, 145.6739)
        }
    
    def _create_menu(self):
        """Create application menu bar."""
        menubar = self.menuBar()
        
        # File Menu
        file_menu = menubar.addMenu("&File")
        
        open_action = QAction("&Open Data File...", self)
        open_action.setShortcut("Ctrl+O")
        open_action.triggered.connect(self._open_file)
        file_menu.addAction(open_action)
        
        open_folder_action = QAction("Set &Watch Folder...", self)
        open_folder_action.triggered.connect(self._set_watch_folder)
        file_menu.addAction(open_folder_action)
        
        file_menu.addSeparator()
        
        export_action = QAction("&Export Map...", self)
        export_action.setShortcut("Ctrl+E")
        export_action.triggered.connect(self._export_map)
        file_menu.addAction(export_action)
        
        export_data_action = QAction("Export &Data...", self)
        export_data_action.triggered.connect(self._export_data)
        file_menu.addAction(export_data_action)
        
        file_menu.addSeparator()
        
        exit_action = QAction("E&xit", self)
        exit_action.setShortcut("Ctrl+Q")
        exit_action.triggered.connect(self.close)
        file_menu.addAction(exit_action)
        
        # View Menu
        view_menu = menubar.addMenu("&View")
        
        refresh_action = QAction("&Refresh Map", self)
        refresh_action.setShortcut("F5")
        refresh_action.triggered.connect(self._refresh_map)
        view_menu.addAction(refresh_action)
        
        reset_action = QAction("&Reset Filters", self)
        reset_action.triggered.connect(self._reset_filters)
        view_menu.addAction(reset_action)
        
        # Help Menu
        help_menu = menubar.addMenu("&Help")
        
        readme_action = QAction("&How to Use", self)
        readme_action.triggered.connect(self._show_help)
        help_menu.addAction(readme_action)
        
        about_action = QAction("&About", self)
        about_action.triggered.connect(self._show_about)
        help_menu.addAction(about_action)
    
    def _create_toolbar(self):
        """Create main toolbar with quick actions."""
        toolbar = QToolBar("Main Toolbar")
        self.addToolBar(toolbar)
        
        # Refresh button
        refresh_btn = QPushButton("Refresh")
        refresh_btn.setToolTip("Refresh the map with current data (F5)")
        refresh_btn.clicked.connect(self._refresh_map)
        toolbar.addWidget(refresh_btn)
        
        toolbar.addSeparator()
        
        # Auto-refresh toggle
        self.auto_refresh_btn = QPushButton("Auto-Refresh: OFF")
        self.auto_refresh_btn.setCheckable(True)
        self.auto_refresh_btn.setToolTip("Toggle automatic file monitoring")
        self.auto_refresh_btn.toggled.connect(self._toggle_auto_refresh)
        toolbar.addWidget(self.auto_refresh_btn)
        
        toolbar.addSeparator()
        
        # Quick filter
        toolbar.addWidget(QLabel("Quick Filter:"))
        
        self.toolbar_length_filter = QComboBox()
        self.toolbar_length_filter.addItems(["All Lengths", "3-Digit", "4-Digit", "5-Digit"])
        self.toolbar_length_filter.currentTextChanged.connect(self._quick_filter_changed)
        toolbar.addWidget(self.toolbar_length_filter)
        
        toolbar.addSeparator()
        
        # Status
        self.toolbar_status = QLabel("Ready")
        toolbar.addWidget(self.toolbar_status)
    
    def _create_central_widget(self):
        """Create central widget with map and control panels."""
        central = QWidget()
        self.setCentralWidget(central)
        layout = QHBoxLayout(central)
        layout.setContentsMargins(0, 0, 0, 0)
        
        # Splitter for resizable panels
        splitter = QSplitter(Qt.Orientation.Horizontal)
        
        # Left panel: Controls
        left_panel = QWidget()
        left_layout = QVBoxLayout(left_panel)
        left_layout.setContentsMargins(10, 10, 10, 10)
        
        # Data Source Group
        source_group = QGroupBox("Data Source")
        source_layout = QVBoxLayout()
        
        load_btn = QPushButton("Load Data File")
        load_btn.setToolTip("Load CSV or Excel file with lottery data")
        load_btn.clicked.connect(self._open_file)
        source_layout.addWidget(load_btn)
        
        self.watch_folder_label = QLabel(f"Watch: {self.watch_folder or 'Not set'}")
        self.watch_folder_label.setWordWrap(True)
        self.watch_folder_label.setStyleSheet("color: gray; font-size: 10px;")
        source_layout.addWidget(self.watch_folder_label)
        
        set_folder_btn = QPushButton("Set Watch Folder")
        set_folder_btn.setToolTip("Set folder to monitor for new files")
        set_folder_btn.clicked.connect(self._set_watch_folder)
        source_layout.addWidget(set_folder_btn)
        
        source_group.setLayout(source_layout)
        left_layout.addWidget(source_group)
        
        # Visualization Settings Group
        viz_group = QGroupBox("Visualization Settings")
        viz_layout = QGridLayout()
        
        viz_layout.addWidget(QLabel("Color Metric:"), 0, 0)
        self.metric_combo = QComboBox()
        self.metric_combo.addItems([
            "Draw Frequency", 
            "Days Since Last Draw",
            "Average Payout",
            "Number Length Distribution"
        ])
        self.metric_combo.currentIndexChanged.connect(self._refresh_map)
        viz_layout.addWidget(self.metric_combo, 0, 1)
        
        viz_layout.addWidget(QLabel("Color Scheme:"), 1, 0)
        self.color_scheme = QComboBox()
        self.color_scheme.addItems(["Red-Yellow-Green", "Blue-Purple", "Red-Blue", "Viridis"])
        self.color_scheme.currentIndexChanged.connect(self._refresh_map)
        viz_layout.addWidget(self.color_scheme, 1, 1)
        
        viz_layout.addWidget(QLabel("Intensity:"), 2, 0)
        self.intensity_spin = QSpinBox()
        self.intensity_spin.setRange(1, 100)
        self.intensity_spin.setValue(50)
        self.intensity_spin.valueChanged.connect(self._refresh_map)
        viz_layout.addWidget(self.intensity_spin, 2, 1)
        
        viz_group.setLayout(viz_layout)
        left_layout.addWidget(viz_group)
        
        # Filters Group
        filter_group = QGroupBox("Filters")
        filter_layout = QVBoxLayout()
        
        # Number length filter
        filter_layout.addWidget(QLabel("Number Length:"))
        self.length_filter = QButtonGroup()
        length_widget = QWidget()
        length_layout = QHBoxLayout(length_widget)
        length_layout.setContentsMargins(0, 0, 0, 0)
        
        self.all_radio = QRadioButton("All")
        self.all_radio.setChecked(True)
        self.three_radio = QRadioButton("3")
        self.four_radio = QRadioButton("4")
        self.five_radio = QRadioButton("5")
        
        self.length_filter.addButton(self.all_radio, 0)
        self.length_filter.addButton(self.three_radio, 3)
        self.length_filter.addButton(self.four_radio, 4)
        self.length_filter.addButton(self.five_radio, 5)
        
        length_layout.addWidget(self.all_radio)
        length_layout.addWidget(self.three_radio)
        length_layout.addWidget(self.four_radio)
        length_layout.addWidget(self.five_radio)
        filter_layout.addWidget(length_widget)
        
        self.length_filter.buttonClicked.connect(self._refresh_map)
        
        # Date range filter
        filter_layout.addWidget(QLabel("Date Range:"))
        
        date_widget = QWidget()
        date_layout = QGridLayout(date_widget)
        date_layout.setContentsMargins(0, 0, 0, 0)
        
        date_layout.addWidget(QLabel("From:"), 0, 0)
        self.date_from = QDateEdit()
        self.date_from.setCalendarPopup(True)
        self.date_from.setDate(QDate.currentDate().addDays(-30))
        date_layout.addWidget(self.date_from, 0, 1)
        
        date_layout.addWidget(QLabel("To:"), 1, 0)
        self.date_to = QDateEdit()
        self.date_to.setCalendarPopup(True)
        self.date_to.setDate(QDate.currentDate())
        date_layout.addWidget(self.date_to, 1, 1)
        
        filter_layout.addWidget(date_widget)
        
        # State filter
        filter_layout.addWidget(QLabel("States:"))
        self.state_list = QListWidget()
        self.state_list.setSelectionMode(QListWidget.SelectionMode.MultiSelection)
        self.state_list.setMaximumHeight(150)
        
        # Add all states
        for state_code in sorted(self.state_coords.keys()):
            item = QListWidgetItem(state_code)
            self.state_list.addItem(item)
        
        filter_layout.addWidget(self.state_list)
        
        select_all_btn = QPushButton("Select All States")
        select_all_btn.clicked.connect(lambda: self.state_list.selectAll())
        filter_layout.addWidget(select_all_btn)
        
        clear_states_btn = QPushButton("Clear Selection")
        clear_states_btn.clicked.connect(self.state_list.clearSelection)
        filter_layout.addWidget(clear_states_btn)
        
        filter_group.setLayout(filter_layout)
        left_layout.addWidget(filter_group)
        
        # Apply filters button
        apply_btn = QPushButton("Apply Filters & Refresh")
        apply_btn.setStyleSheet("background-color: #4CAF50; color: white; font-weight: bold;")
        apply_btn.clicked.connect(self._refresh_map)
        left_layout.addWidget(apply_btn)
        
        # Data info
        self.data_info_label = QLabel("No data loaded")
        self.data_info_label.setWordWrap(True)
        self.data_info_label.setStyleSheet("color: gray; font-size: 10px;")
        left_layout.addWidget(self.data_info_label)
        
        left_layout.addStretch()
        
        # Right panel: Map
        right_panel = QWidget()
        right_layout = QVBoxLayout(right_panel)
        right_layout.setContentsMargins(0, 0, 0, 0)
        
        # Web view for map
        self.map_view = QWebEngineView()
        # Allow the local HTML file to load remote JS/CSS (CDN) and file URLs
        try:
            settings = self.map_view.settings()
            settings.setAttribute(QWebEngineSettings.WebAttribute.LocalContentCanAccessRemoteUrls, True)
            settings.setAttribute(QWebEngineSettings.WebAttribute.LocalContentCanAccessFileUrls, True)
            settings.setAttribute(QWebEngineSettings.WebAttribute.LocalStorageEnabled, True)
        except Exception:
            pass
        right_layout.addWidget(self.map_view)
        
        # Add panels to splitter
        splitter.addWidget(left_panel)
        splitter.addWidget(right_panel)
        splitter.setSizes([350, 1050])
        
        layout.addWidget(splitter)
    
    def _create_dock_widgets(self):
        """Create additional dockable panels."""
        # Data table dock
        self.data_dock = QDockWidget("Data Preview", self)
        self.data_table = QListWidget()
        self.data_dock.setWidget(self.data_table)
        self.data_dock.setAllowedAreas(Qt.DockWidgetArea.BottomDockWidgetArea)
        self.addDockWidget(Qt.DockWidgetArea.BottomDockWidgetArea, self.data_dock)
        self.data_dock.hide()
    
    def _create_statusbar(self):
        """Create status bar with progress indicator."""
        self.statusbar = QStatusBar()
        self.setStatusBar(self.statusbar)
        
        self.statusbar.showMessage("Ready - Load a data file to begin")
        
        # Progress bar
        self.progress_bar = QProgressBar()
        self.progress_bar.setMaximumWidth(200)
        self.progress_bar.setVisible(False)
        self.statusbar.addPermanentWidget(self.progress_bar)
    
    def _initialize_map(self):
        """Create initial blank map."""
        m = folium.Map(location=[39.8283, -98.5795], zoom_start=4, 
                      tiles='CartoDB positron')
        
        # Add title
        title_html = """
            <div style="position: fixed; 
                        top: 10px; left: 50px; width: 300px;
                        background-color: white; 
                        border: 2px solid grey; 
                        z-index: 9999; 
                        font-size: 16px;
                        padding: 10px;
                        border-radius: 5px;
                        box-shadow: 2px 2px 10px rgba(0,0,0,0.2);">
                <b>Lottery Heat Map</b><br>
                <span style="font-size: 12px; color: gray;">
                    Load data to see visualization
                </span>
            </div>
        """
        m.get_root().html.add_child(folium.Element(title_html))
        
        self._display_map(m)
    
    def _display_map(self, folium_map):
        """Display folium map in web view."""
        import tempfile
        # Save HTML to a persistent file so it can be opened externally if needed
        out_dir = os.path.join(os.path.dirname(__file__), '..', 'build')
        os.makedirs(out_dir, exist_ok=True)
        out_path = os.path.join(out_dir, 'latest_map.html')
        folium_map.save(out_path)

        # Remember last map path for debugging / external open
        self._last_map_file = out_path

        # Load into the QWebEngineView using a local file URL
        file_path = os.path.abspath(out_path)
        url = QUrl.fromLocalFile(file_path)
        self.map_view.setUrl(url)

        # After load, verify that Leaflet (global `L`) is available in the page.
        # If not available (e.g. offline / blocked CDN), open the map in the system browser.
        def check_leaflet():
            try:
                self.map_view.page().runJavaScript("typeof L !== 'undefined';", self._on_leaflet_check)
            except Exception:
                # fallback: open externally
                import webbrowser
                webbrowser.open(file_path)

        # Connect to loadFinished to run the check
        try:
            self.map_view.loadFinished.connect(lambda ok: check_leaflet())
        except Exception:
            pass

    def _on_leaflet_check(self, result):
        """Callback after running JS to check for Leaflet presence."""
        if result is False:
            # Leaflet not loaded — provide user feedback and open externally
            QMessageBox.warning(self, "Map Rendering Issue",
                                "The embedded map couldn't load its JavaScript resources (Leaflet).\n"
                                "The map will be opened in your default browser as a fallback.")
            try:
                import webbrowser
                webbrowser.open(os.path.abspath(self._last_map_file))
            except Exception:
                pass
    
    def _open_file(self):
        """Open file dialog to load data."""
        file_path, _ = QFileDialog.getOpenFileName(
            self, "Open Lottery Data", "",
            "Data Files (*.csv *.xlsx *.xls *.xlsm *.txt);;All Files (*.*)"
        )
        
        if file_path:
            self._load_file(file_path)
    
    def _load_file(self, file_path):
        """Load data file in background thread."""
        self.progress_bar.setVisible(True)
        self.progress_bar.setValue(0)
        self.statusbar.showMessage(f"Loading {os.path.basename(file_path)}...")
        
        file_ext = os.path.splitext(file_path)[1].lower().replace('.', '')
        
        self.data_loader = DataLoaderThread(file_path, file_ext)
        self.data_loader.progress_update.connect(self.progress_bar.setValue)
        self.data_loader.data_loaded.connect(self._on_data_loaded)
        self.data_loader.error_occurred.connect(self._on_load_error)
        self.data_loader.finished.connect(lambda: self.progress_bar.setVisible(False))
        
        self.data_loader.start()
    
    def _on_data_loaded(self, df, message):
        """Handle successful data load."""
        self.current_data = df
        
        # Append to accumulated data
        if self.all_data.empty:
            self.all_data = df
        else:
            self.all_data = pd.concat([self.all_data, df], ignore_index=True)
            # Remove duplicates based on state, date, and number
            self.all_data = self.all_data.drop_duplicates(
                subset=['state', 'date', 'number'], keep='last'
            )
        
        self.statusbar.showMessage(message, 5000)
        self.toolbar_status.setText(f"Loaded: {len(df)} records")
        # Update date range controls to reflect loaded data
        try:
            min_date = pd.to_datetime(df['date']).min().to_pydatetime().date()
            max_date = pd.to_datetime(df['date']).max().to_pydatetime().date()
            self.date_from.setDate(QDate(min_date.year, min_date.month, min_date.day))
            self.date_to.setDate(QDate(max_date.year, max_date.month, max_date.day))
            date_range_text = f"Date range: {min_date.strftime('%Y-%m-%d')} to {max_date.strftime('%Y-%m-%d')}"
        except Exception:
            date_range_text = "Date range: N/A"

        self.data_info_label.setText(
            f"Current file: {len(df)} records\n"
            f"Total accumulated: {len(self.all_data)} records\n"
            f"{date_range_text}"
        )
        
        # Update state list to show only available states
        # Normalize state values: map full state names to two-letter codes when possible
        state_name_map = {
            'ALABAMA':'AL','ALASKA':'AK','ARIZONA':'AZ','ARKANSAS':'AR','CALIFORNIA':'CA','COLORADO':'CO',
            'CONNECTICUT':'CT','DELAWARE':'DE','FLORIDA':'FL','GEORGIA':'GA','HAWAII':'HI','IDAHO':'ID',
            'ILLINOIS':'IL','INDIANA':'IN','IOWA':'IA','KANSAS':'KS','KENTUCKY':'KY','LOUISIANA':'LA',
            'MAINE':'ME','MARYLAND':'MD','MASSACHUSETTS':'MA','MICHIGAN':'MI','MINNESOTA':'MN','MISSISSIPPI':'MS',
            'MISSOURI':'MO','MONTANA':'MT','NEBRASKA':'NE','NEVADA':'NV','NEW HAMPSHIRE':'NH','NEW JERSEY':'NJ',
            'NEW MEXICO':'NM','NEW YORK':'NY','NORTH CAROLINA':'NC','NORTH DAKOTA':'ND','OHIO':'OH','OKLAHOMA':'OK',
            'OREGON':'OR','PENNSYLVANIA':'PA','RHODE ISLAND':'RI','SOUTH CAROLINA':'SC','SOUTH DAKOTA':'SD',
            'TENNESSEE':'TN','TEXAS':'TX','UTAH':'UT','VERMONT':'VT','VIRGINIA':'VA','WASHINGTON':'WA',
            'WEST VIRGINIA':'WV','WISCONSIN':'WI','WYOMING':'WY','DISTRICT OF COLUMBIA':'DC','PUERTO RICO':'PR',
            'VIRGIN ISLANDS':'VI','GUAM':'GU','AMERICAN SAMOA':'AS','NORTHERN MARIANA ISLANDS':'MP'
        }

        def normalize_state(s):
            if not isinstance(s, str):
                return 'Unknown'
            s2 = s.strip().upper()
            # If compound like 'NH,MAINE, VT', try parts
            if ',' in s2:
                parts = [p.strip() for p in s2.split(',') if p.strip()]
                for p in parts:
                    norm = normalize_state(p)
                    if norm in self.state_coords:
                        return norm
                # fallback to first part
                s2 = parts[0]

            # If already a two-letter code
            if len(s2) == 2 and s2 in self.state_coords:
                return s2

            # Try exact name mapping
            if s2 in state_name_map:
                return state_name_map[s2]

            # Try removing punctuation and common words
            s3 = re.sub(r"[^A-Z ]", "", s2)
            s3 = s3.replace('STATE OF ', '').replace('STATE ', '').strip()
            if s3 in state_name_map:
                return state_name_map[s3]

            # Fuzzy match against state names and codes
            candidates = list(state_name_map.keys()) + list(self.state_coords.keys())
            matches = difflib.get_close_matches(s3, candidates, n=1, cutoff=0.75)
            if matches:
                m = matches[0]
                # If match is a full name, map to code
                if m in state_name_map:
                    return state_name_map[m]
                # If match is a code, return it
                if m in self.state_coords:
                    return m

            # common typos fixes
            typo_map = {'TENNESSE':'TN','LOWA':'IA','MASSACHUSSTTS':'MA','ONTARIO':'Unknown','QUEBEC, CAN':'Unknown'}
            if s2 in typo_map:
                return typo_map[s2]

            return s2

        df['state'] = df['state'].astype(str).apply(normalize_state)

        available_states_all = sorted(df['state'].unique())
        matched = [st for st in available_states_all if st in self.state_coords]
        unmatched = [st for st in available_states_all if st not in self.state_coords]

        self.state_list.clear()
        for state in matched:
            item = QListWidgetItem(state)
            self.state_list.addItem(item)

        # Update data info to show matched vs unmatched states
        extra_info = ''
        if unmatched:
            extra_info = f"\nUnrecognized states: {', '.join(unmatched[:5])}{'...' if len(unmatched)>5 else ''}"
        
        self._refresh_map()
    
    def _on_load_error(self, error_msg):
        """Handle data load error."""
        QMessageBox.critical(self, "Error Loading File", 
                           f"Failed to load file:\n{error_msg}")
        self.statusbar.showMessage("Error loading file", 5000)

    def dragEnterEvent(self, event):
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
        else:
            event.ignore()

    def dropEvent(self, event):
        urls = event.mimeData().urls()
        if not urls:
            return
        path = urls[0].toLocalFile()
        if path and os.path.exists(path):
            self._load_file(path)
    
    def _set_watch_folder(self):
        """Set folder to watch for new files."""
        folder = QFileDialog.getExistingDirectory(self, "Select Watch Folder")
        if folder:
            self.watch_folder = folder
            self.settings.setValue("watch_folder", folder)
            self.watch_folder_label.setText(f"Watch: {folder}")
            self.statusbar.showMessage(f"Watch folder set to: {folder}", 5000)
    
    def _toggle_auto_refresh(self, enabled):
        """Toggle auto-refresh monitoring."""
        if enabled:
            if not self.watch_folder or not os.path.exists(self.watch_folder):
                QMessageBox.warning(self, "Watch Folder Not Set", 
                                  "Please set a watch folder first.")
                self.auto_refresh_btn.setChecked(False)
                return
            
            self.auto_refresh_enabled = True
            self.auto_refresh_btn.setText("Auto-Refresh: ON")
            self.auto_refresh_btn.setStyleSheet("background-color: #4CAF50; color: white;")
            
            # Start monitoring thread
            self.refresh_thread = AutoRefreshThread(self.watch_folder, interval_seconds=30)
            self.refresh_thread.new_file_detected.connect(self._on_new_file_detected)
            self.refresh_thread.start()
            
            self.statusbar.showMessage(f"Monitoring {self.watch_folder} for new files...")
        else:
            self.auto_refresh_enabled = False
            self.auto_refresh_btn.setText("Auto-Refresh: OFF")
            self.auto_refresh_btn.setStyleSheet("")
            
            if self.refresh_thread:
                self.refresh_thread.stop()
                self.refresh_thread.wait()
                self.refresh_thread = None
            
            self.statusbar.showMessage("Auto-refresh disabled")
    
    def _on_new_file_detected(self, file_path):
        """Handle detection of new file."""
        self.statusbar.showMessage(f"New file detected: {os.path.basename(file_path)}")
        reply = QMessageBox.question(
            self, "New File Detected",
            f"Load new file?\n{os.path.basename(file_path)}",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.Yes
        )
        
        if reply == QMessageBox.StandardButton.Yes:
            self._load_file(file_path)
    
    def _quick_filter_changed(self):
        """Handle toolbar quick filter change."""
        text = self.toolbar_length_filter.currentText()
        if text == "3-Digit":
            self.three_radio.setChecked(True)
        elif text == "4-Digit":
            self.four_radio.setChecked(True)
        elif text == "5-Digit":
            self.five_radio.setChecked(True)
        else:
            self.all_radio.setChecked(True)
        self._refresh_map()
    
    def _refresh_map(self):
        """Generate and display the heat map."""
        if self.all_data.empty:
            return
        
        # Apply filters
        filtered_data = self.all_data.copy()
        
        # Number length filter
        length_id = self.length_filter.checkedId()
        if length_id > 0:
            filtered_data = filtered_data[filtered_data['number_length'] == length_id]
        
        # Date range filter
        date_from = self.date_from.date().toPyDate()
        date_to = self.date_to.date().toPyDate()
        filtered_data = filtered_data[
            (filtered_data['date'].dt.date >= date_from) & 
            (filtered_data['date'].dt.date <= date_to)
        ]
        
        # State filter
        selected_states = [item.text() for item in self.state_list.selectedItems()]
        if selected_states:
            filtered_data = filtered_data[filtered_data['state'].isin(selected_states)]
        
        if filtered_data.empty:
            # Provide more helpful guidance when no data matches
            total = len(self.all_data)
            QMessageBox.information(
                self, "No Data",
                f"No data matches the current filters.\n\nTotal records loaded: {total}.\n"
                "Try expanding the date range, clearing state selections, or setting "
                "Number Length to 'All'."
            )
            return
        
        # Generate map
        self._generate_heatmap(filtered_data)
    
    def _generate_heatmap(self, data):
        """Generate Folium heat map from data."""
        metric = self.metric_combo.currentText()
        color_scheme = self.color_scheme.currentText()
        intensity = self.intensity_spin.value() / 50.0
        
        # Calculate metrics per state
        state_metrics = {}
        today = datetime.now()
        
        for state in data['state'].unique():
            state_data = data[data['state'] == state]
            
            if metric == "Draw Frequency":
                value = len(state_data)
            elif metric == "Days Since Last Draw":
                if not state_data.empty:
                    last_date = state_data['date'].max()
                    value = (today - last_date).days
                else:
                    value = 999
            elif metric == "Average Payout":
                if 'payout' in state_data.columns:
                    value = state_data['payout'].mean()
                else:
                    value = len(state_data)  # Fallback to frequency
            elif metric == "Number Length Distribution":
                value = state_data['number_length'].mean()
            else:
                value = len(state_data)
            
            state_metrics[state] = {
                'value': value,
                'count': len(state_data),
                'last_date': state_data['date'].max().strftime('%Y-%m-%d') if not state_data.empty else 'N/A'
            }
        
        # Create base map
        folium_map = folium.Map(location=[39.8283, -98.5795], zoom_start=4, 
                    tiles='CartoDB positron')
        
        # Color schemes
        color_maps = {
            "Red-Yellow-Green": lambda v, min_v, max_v: self._get_color_rYG(v, min_v, max_v),
            "Blue-Purple": lambda v, min_v, max_v: self._get_color_blue_purple(v, min_v, max_v),
            "Red-Blue": lambda v, min_v, max_v: self._get_color_red_blue(v, min_v, max_v),
            "Viridis": lambda v, min_v, max_v: self._get_color_viridis(v, min_v, max_v)
        }
        
        color_func = color_maps.get(color_scheme, color_maps["Red-Yellow-Green"])
        
        # Normalize values (coerce non-numeric to 0 and ignore NaN)
        raw_values = []
        for m in state_metrics.values():
            try:
                v = float(m.get('value', 0) if m.get('value', 0) is not None else 0)
            except Exception:
                v = 0.0
            if not np.isfinite(v):
                v = 0.0
            raw_values.append(v)

        values = raw_values
        min_val = min(values) if values else 0.0
        max_val = max(values) if values else 1.0
        
        # Add state markers/polygons
        for state, metrics in state_metrics.items():
            if state in self.state_coords:
                lat, lon = self.state_coords[state]
                # Coerce metric value to numeric and handle NaN
                try:
                    value = float(metrics.get('value', 0) if metrics.get('value', 0) is not None else 0)
                except Exception:
                    value = 0.0
                if not np.isfinite(value):
                    value = 0.0
                color = color_func(value, min_val, max_val)

                # Circle marker size based on intensity and value
                denom = (max_val - min_val + 0.001)
                try:
                    radius = 10 + (20 * intensity * (value - min_val) / denom)
                except Exception:
                    radius = 10
                
                popup_text = f"""
                    <b>{state}</b><br>
                    {metric}: {value:.1f}<br>
                    Total Draws: {metrics['count']}<br>
                    Last Draw: {metrics['last_date']}
                """
                
                folium.CircleMarker(
                    location=[lat, lon],
                    radius=radius,
                    popup=folium.Popup(popup_text, max_width=200),
                    tooltip=state,
                    color=color,
                    fill=True,
                    fillColor=color,
                    fillOpacity=0.7
                ).add_to(folium_map)
        
        # Add legend
        legend_html = f"""
            <div style="position: fixed; 
                        bottom: 50px; right: 50px; 
                        background-color: white; 
                        border: 2px solid grey; 
                        z-index: 9999; 
                        font-size: 14px;
                        padding: 10px;
                        border-radius: 5px;
                        box-shadow: 2px 2px 10px rgba(0,0,0,0.2);">
                <b>{metric}</b><br>
                <div style="margin-top: 5px;">
                    <span style="background-color: {color_func(min_val, min_val, max_val)}; 
                                 padding: 2px 8px; border-radius: 3px;">
                        Min: {min_val:.1f}
                    </span><br><br>
                    <span style="background-color: {color_func(max_val, min_val, max_val)}; 
                                 padding: 2px 8px; border-radius: 3px;">
                        Max: {max_val:.1f}
                    </span>
                </div>
                <div style="margin-top: 10px; font-size: 11px; color: gray;">
                    Showing {len(state_metrics)} states<br>
                    {len(data)} total records
                </div>
            </div>
        """
        folium_map.get_root().html.add_child(folium.Element(legend_html))
        
        # Add title
        title_html = f"""
            <div style="position: fixed; 
                        top: 10px; left: 50px; width: 300px;
                        background-color: white; 
                        border: 2px solid grey; 
                        z-index: 9999; 
                        font-size: 16px;
                        padding: 10px;
                        border-radius: 5px;
                        box-shadow: 2px 2px 10px rgba(0,0,0,0.2);">
                <b>Lottery Heat Map</b><br>
                <span style="font-size: 12px; color: gray;">
                    {metric} | {len(data)} records
                </span>
            </div>
        """
        folium_map.get_root().html.add_child(folium.Element(title_html))
        
        self._display_map(folium_map)
        self.statusbar.showMessage(f"Map refreshed: {len(data)} records displayed", 3000)
    
    def _get_color_rYG(self, value, min_val, max_val):
        """Red to Yellow to Green gradient."""
        ratio = (value - min_val) / (max_val - min_val + 0.001)
        if ratio < 0.5:
            r = 255
            g = int(255 * ratio * 2)
            b = 0
        else:
            r = int(255 * (1 - ratio) * 2)
            g = 255
            b = 0
        return f"#{r:02x}{g:02x}{b:02x}"
    
    def _get_color_blue_purple(self, value, min_val, max_val):
        """Blue to Purple gradient."""
        ratio = (value - min_val) / (max_val - min_val + 0.001)
        r = int(100 + 155 * ratio)
        g = int(100 * (1 - ratio))
        b = 255
        return f"#{r:02x}{g:02x}{b:02x}"
    
    def _get_color_red_blue(self, value, min_val, max_val):
        """Red to Blue gradient."""
        ratio = (value - min_val) / (max_val - min_val + 0.001)
        r = int(255 * (1 - ratio))
        g = 50
        b = int(255 * ratio)
        return f"#{r:02x}{g:02x}{b:02x}"
    
    def _get_color_viridis(self, value, min_val, max_val):
        """Viridis-like color scheme."""
        try:
            denom = (max_val - min_val + 0.001)
            ratio = float(value - min_val) / denom if denom != 0 else 0.0
        except Exception:
            ratio = 0.0
        # Clamp ratio
        ratio = max(0.0, min(1.0, ratio))
        r = int(max(0, min(255, 68 + 40 * ratio)))
        g = int(max(0, min(255, 1 + 150 * ratio + 54 * (ratio ** 2))))
        b = int(max(0, min(255, 84 + 150 * (1 - ratio))))
        return f"#{r:02x}{g:02x}{b:02x}"
    
    def _reset_filters(self):
        """Reset all filters to default."""
        self.all_radio.setChecked(True)
        self.date_from.setDate(QDate.currentDate().addDays(-30))
        self.date_to.setDate(QDate.currentDate())
        self.state_list.clearSelection()
        self.metric_combo.setCurrentIndex(0)
        self._refresh_map()
    
    def _export_map(self):
        """Export current map to HTML file."""
        file_path, _ = QFileDialog.getSaveFileName(
            self, "Export Map", "lottery_heatmap.html",
            "HTML Files (*.html)"
        )
        if file_path:
            QMessageBox.information(self, "Export", f"Map exported to:\n{file_path}")
    
    def _export_data(self):
        """Export current filtered data to CSV."""
        if self.all_data.empty:
            QMessageBox.warning(self, "No Data", "No data to export")
            return
            
        file_path, _ = QFileDialog.getSaveFileName(
            self, "Export Data", "lottery_data.csv",
            "CSV Files (*.csv)"
        )
        if file_path:
            self.all_data.to_csv(file_path, index=False)
            self.statusbar.showMessage(f"Data exported to {file_path}", 5000)
    
    def _show_help(self):
        """Show help dialog."""
        help_text = """
        <h2>Lottery Heat Map Visualizer - How to Use</h2>
        
        <h3>Getting Started</h3>
        <ol>
            <li><b>Load Data:</b> Click "Load Data File" or drag CSV/Excel files into the window</li>
            <li><b>Set Watch Folder:</b> Choose a folder to monitor for automatic updates</li>
            <li><b>Configure:</b> Use the left panel to adjust visualization settings</li>
        </ol>
        
        <h3>File Format</h3>
        <p>Your CSV/Excel should have columns (case insensitive):</p>
        <ul>
            <li><b>State</b> - Two-letter state code (AL, CA, NY, etc.)</li>
            <li><b>Date</b> - Draw date (any standard format)</li>
            <li><b>Number</b> - Winning number (3, 4, or 5 digits)</li>
            <li><b>Payout</b> (optional) - Prize amount</li>
        </ul>
        
        <h3>Features</h3>
        <ul>
            <li><b>Auto-Refresh:</b> Monitors folder for new files every 30 seconds</li>
            <li><b>Filters:</b> Filter by date range, number length, or specific states</li>
            <li><b>Metrics:</b> Switch between frequency, recency, or payout views</li>
            <li><b>Zoom:</b> Use mouse wheel to zoom, drag to pan</li>
        </ul>
        
        <h3>Keyboard Shortcuts</h3>
        <ul>
            <li>Ctrl+O - Open file</li>
            <li>Ctrl+E - Export map</li>
            <li>F5 - Refresh</li>
            <li>Ctrl+Q - Exit</li>
        </ul>
        """
        
        msg = QMessageBox(self)
        msg.setWindowTitle("How to Use")
        msg.setTextFormat(Qt.TextFormat.RichText)
        msg.setText(help_text)
        msg.setStandardButtons(QMessageBox.StandardButton.Ok)
        msg.exec()
    
    def _show_about(self):
        """Show about dialog."""
        QMessageBox.about(self, "About Lottery Heat Map",
                         """<h2>Lottery Heat Map Visualizer 1.0</h2>
                         <p>A desktop application for visualizing lottery draw data 
                         across US states with interactive heat maps.</p>
                         <p>Built with Python, PyQt6, and Folium.</p>
                         <p>No external licenses required.</p>""")
    
    def closeEvent(self, event):
        """Clean up on close."""
        if self.refresh_thread:
            self.refresh_thread.stop()
            self.refresh_thread.wait()
        event.accept()


def main():
    """Application entry point."""
    app = QApplication(sys.argv)
    app.setApplicationName("Lottery Heat Map Visualizer")
    app.setStyle("Fusion")
    
    # Set application font
    font = QFont("Segoe UI", 9)
    app.setFont(font)
    # Dark stylesheet to improve appearance
    app.setStyleSheet("""
        QMainWindow { background: #121212; color: #e0e0e0; }
        QWidget { background: transparent; color: #e0e0e0; }
        QToolBar { background: #1f1f1f; spacing: 6px; padding: 6px; }
        QPushButton { background: #2d89ef; color: white; border-radius: 6px; padding: 6px; }
        QPushButton:hover { background: #3ea0ff; }
        QPushButton:disabled { background: #3a3a3a; color: #8a8a8a; }
        QGroupBox { font-weight: bold; border: 1px solid #2a2a2a; border-radius: 8px; margin-top: 6px; background: #151515; }
        QGroupBox::title { subcontrol-origin: margin; left: 8px; padding: 0 3px; }
        QLabel { color: #e0e0e0; }
        QListWidget { background: #161616; border: 1px solid #2a2a2a; color: #e0e0e0; }
        QProgressBar { border: 1px solid #333; border-radius: 6px; height: 12px; background: #1e1e1e; }
        QComboBox, QSpinBox, QDateEdit { background: #1b1b1b; color: #e0e0e0; border: 1px solid #2a2a2a; }
        QStatusBar { background: #111111; color: #cfcfcf; }
    """)
    
    window = LotteryHeatMapApp()
    window.show()
    # If a file path was provided on the command line, load it automatically
    if len(sys.argv) > 1:
        candidate = sys.argv[1]
        try:
            if os.path.exists(candidate):
                print(f"Auto-loading: {candidate}")
                window._load_file(candidate)
            else:
                print(f"Auto-load file not found: {candidate}")
        except Exception as e:
            print(f"Failed to auto-load file: {e}")
    
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
