import sys
import time
import threading
import psutil
import numpy as np
from PyQt5.QtWidgets import *
from PyQt5.QtCore import *
from PyQt5.QtGui import *
import pyqtgraph as pg
import multiprocessing
import ctypes
import wmi
import winreg
import subprocess

class ThrottlingTest(QMainWindow):
    update_signal = pyqtSignal(dict)
    
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Throttling Test - Мониторинг процессора")
        self.setGeometry(100, 100, 1400, 900)
        
        self.running = False
        self.test_time = 0
        self.cpu_freq_history = []
        self.freq_percent_history = []
        self.temp_history = []
        self.time_history = []
        self.load_processes = []
        self.cpu_usage_history = []
        self.base_freq = self.get_base_frequency()
        self.freq_counter = 0
        self.temp_method = None
        self.test_duration = 60  # Длительность теста в секундах (по умолчанию 60)
        self.test_start_time = 0
        self.remaining_time = 0
        
        self.update_signal.connect(self.update_ui_data)
        self.init_ui()
        
        self.timer = QTimer()
        self.timer.timeout.connect(self.update_plots)
        self.timer.start(200)
        
        # Таймер для отсчета времени
        self.countdown_timer = QTimer()
        self.countdown_timer.timeout.connect(self.update_countdown)
        
        # Определяем лучший метод получения температуры
        self.detect_temp_method()
        
    def detect_temp_method(self):
        """Определение доступного метода получения температуры"""
        print("\n🔍 ПОИСК МЕТОДА ПОЛУЧЕНИЯ ТЕМПЕРАТУРЫ")
        print("=" * 50)
        
        # Метод 1: WMI Win32_PerfFormattedData_Counters_ThermalZoneInformation
        try:
            import win32com.client
            wmi = win32com.client.GetObject("winmgmts:")
            temps = wmi.ExecQuery("SELECT * FROM Win32_PerfFormattedData_Counters_ThermalZoneInformation")
            for temp in temps:
                if hasattr(temp, 'Temperature'):
                    self.temp_method = 'wmi_perf'
                    print("✅ Метод WMI Performance доступен")
                    return
        except:
            pass
            
        # Метод 2: WMI MSAcpi_ThermalZoneTemperature
        try:
            import win32com.client
            wmi = win32com.client.GetObject("winmgmts:")
            temps = wmi.ExecQuery("SELECT * FROM MSAcpi_ThermalZoneTemperature")
            for temp in temps:
                if hasattr(temp, 'CurrentTemperature'):
                    self.temp_method = 'wmi_acpi'
                    print("✅ Метод WMI ACPI доступен")
                    return
        except:
            pass
            
        # Метод 3: Через реестр
        try:
            key = winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, 
                               r"HARDWARE\DESCRIPTION\System\CentralProcessor\0")
            try:
                winreg.QueryValueEx(key, "Temperature")
                self.temp_method = 'registry'
                print("✅ Метод реестра доступен")
                return
            except:
                pass
        except:
            pass
            
        # Метод 4: Через PowerShell
        try:
            result = subprocess.run(
                ['powershell', '-Command', 
                 'Get-WmiObject -Namespace root/wmi -Class MSAcpi_ThermalZoneTemperature | Select-Object -First 1 CurrentTemperature'],
                capture_output=True, text=True, timeout=2
            )
            if 'CurrentTemperature' in result.stdout:
                self.temp_method = 'powershell'
                print("✅ Метод PowerShell доступен")
                return
        except:
            pass
            
        # Если ничего не работает - симуляция
        self.temp_method = 'simulation'
        print("⚠️ Реальные датчики не найдены, используется симуляция")
        print("   (температура будет рассчитываться на основе нагрузки CPU)")
        
        print("=" * 50)
        
    def get_base_frequency(self):
        """Получение базовой частоты процессора"""
        try:
            c = wmi.WMI()
            for cpu in c.Win32_Processor():
                if hasattr(cpu, 'MaxClockSpeed'):
                    return int(cpu.MaxClockSpeed)
        except:
            pass
        return 2400
        
    def get_real_temperature(self):
        """Получение РЕАЛЬНОЙ температуры процессора"""
        # МЕТОД 1: WMI Performance
        if self.temp_method == 'wmi_perf':
            try:
                import win32com.client
                wmi = win32com.client.GetObject("winmgmts:")
                temps = wmi.ExecQuery("SELECT * FROM Win32_PerfFormattedData_Counters_ThermalZoneInformation")
                for t in temps:
                    if hasattr(t, 'Temperature'):
                        temp_c = (t.Temperature / 10.0) - 273.15
                        if temp_c > 0 and temp_c < 120:
                            return temp_c
            except:
                pass
                
        # МЕТОД 2: WMI ACPI
        if self.temp_method == 'wmi_acpi':
            try:
                import win32com.client
                wmi = win32com.client.GetObject("winmgmts:")
                temps = wmi.ExecQuery("SELECT * FROM MSAcpi_ThermalZoneTemperature")
                for t in temps:
                    if hasattr(t, 'CurrentTemperature'):
                        temp_c = (t.CurrentTemperature / 10.0) - 273.15
                        if temp_c > 0 and temp_c < 120:
                            return temp_c
            except:
                pass
                
        # МЕТОД 3: PowerShell
        if self.temp_method == 'powershell':
            try:
                result = subprocess.run(
                    ['powershell', '-Command', 
                     'Get-WmiObject -Namespace root/wmi -Class MSAcpi_ThermalZoneTemperature | Select-Object -First 1 CurrentTemperature'],
                    capture_output=True, text=True, timeout=2
                )
                lines = result.stdout.strip().split('\n')
                for line in lines:
                    if line.strip().isdigit():
                        temp_c = (int(line.strip()) / 10.0) - 273.15
                        if temp_c > 0 and temp_c < 120:
                            return temp_c
            except:
                pass
                
        # МЕТОД 4: Через psutil
        try:
            temps = psutil.sensors_temperatures()
            if temps:
                for name, entries in temps.items():
                    for entry in entries:
                        if entry.current > 0 and entry.current < 120:
                            return entry.current
        except:
            pass
            
        # МЕТОД 5: Симуляция на основе нагрузки
        if self.running:
            cpu_percent = psutil.cpu_percent(interval=0.1)
            base_temp = 35 + (cpu_percent / 100) * 45
            if hasattr(self, 'last_temp') and self.last_temp > base_temp:
                base_temp = self.last_temp - 0.3
            noise = np.random.normal(0, 1.5)
            temp = max(30, min(100, base_temp + noise))
            self.last_temp = temp
            return temp
            
        return 30 + np.random.normal(0, 2)
        
    def get_cpu_data(self):
        """Получение данных о частоте"""
        try:
            c = wmi.WMI()
            for cpu in c.Win32_PerfFormattedData_Counters_ProcessorInformation():
                freq = int(cpu.ProcessorFrequency) if hasattr(cpu, 'ProcessorFrequency') else 0
                percent = int(cpu.PercentofMaximumFrequency) if hasattr(cpu, 'PercentofMaximumFrequency') else 0
                
                if freq > 0:
                    self.freq_counter += 1
                    return freq, percent
        except:
            pass
        return self.base_freq, 100
        
    def init_ui(self):
        central_widget = QWidget()
        self.setCentralWidget(central_widget)
        main_layout = QVBoxLayout(central_widget)
        
        # Верхняя панель с информацией
        info_panel = QGridLayout()
        
        info_items = [
            ("CPU Загрузка:", "cpu_label", "0%", "#3498db"),
            ("Частота:", "freq_label", f"{self.base_freq} MHz", "#2ecc71"),
            ("% от макс:", "percent_label", "100%", "#f39c12"),
            ("Температура:", "temp_label", "0°C", "#e74c3c"),
            ("Осталось:", "time_label", "0с", "#9b59b6"),
            ("Статус:", "status_label", "Остановлен", "#e74c3c"),
        ]
        
        for i, (text, attr, value, color) in enumerate(info_items):
            label = QLabel(f"{text} {value}")
            label.setStyleSheet(f"""
                QLabel {{
                    background-color: #f8f9fa;
                    border: 1px solid #dee2e6;
                    border-radius: 5px;
                    padding: 8px 15px;
                    font-size: 13px;
                    font-weight: bold;
                    color: {color};
                }}
            """)
            setattr(self, attr, label)
            info_panel.addWidget(label, i // 3, i % 3)
            
        main_layout.addLayout(info_panel)
        
        # Панель управления временем
        time_control_panel = QHBoxLayout()
        time_control_panel.addWidget(QLabel("Длительность теста:"))
        
        self.time_combo = QComboBox()
        self.time_combo.addItems(["30 сек", "60 сек", "120 сек", "300 сек", "600 сек", "∞ (без ограничения)"])
        self.time_combo.setCurrentIndex(1)  # 60 секунд по умолчанию
        self.time_combo.setStyleSheet("""
            QComboBox {
                padding: 5px 15px;
                border: 1px solid #bdc3c7;
                border-radius: 5px;
                background-color: white;
                font-size: 12px;
            }
            QComboBox:hover {
                border-color: #3498db;
            }
        """)
        time_control_panel.addWidget(self.time_combo)
        
        time_control_panel.addStretch()
        
        # Кнопка принудительной остановки
        self.force_stop_btn = QPushButton("⏹ ОСТАНОВИТЬ ТЕСТ")
        self.force_stop_btn.setStyleSheet("""
            QPushButton {
                background-color: #e74c3c;
                color: white;
                border: none;
                padding: 8px 20px;
                font-size: 12px;
                font-weight: bold;
                border-radius: 5px;
            }
            QPushButton:hover { background-color: #c0392b; }
        """)
        self.force_stop_btn.clicked.connect(self.stop_test)
        self.force_stop_btn.setEnabled(False)
        time_control_panel.addWidget(self.force_stop_btn)
        
        main_layout.addLayout(time_control_panel)
        
        # Графики
        graphs_widget = QWidget()
        graphs_layout = QGridLayout(graphs_widget)
        
        # График частоты
        self.freq_plot = pg.PlotWidget()
        self.freq_plot.setBackground('w')
        self.freq_plot.setTitle("Частота процессора", color="#2c3e50", size="12pt")
        self.freq_plot.setLabel('left', 'Частота (MHz)', color="#2c3e50")
        self.freq_plot.setLabel('bottom', 'Время (с)', color="#2c3e50")
        self.freq_plot.showGrid(x=True, y=True, alpha=0.3)
        self.freq_plot.setYRange(self.base_freq * 0.5, self.base_freq * 1.1)
        self.freq_curve = self.freq_plot.plot(pen=pg.mkPen(color=(52, 152, 219), width=2))
        self.base_line = self.freq_plot.plot(
            [0, 100], [self.base_freq, self.base_freq],
            pen=pg.mkPen(color=(52, 152, 219, 100), width=1, style=Qt.DashLine)
        )
        graphs_layout.addWidget(self.freq_plot, 0, 0)
        
        # График процента частоты
        self.percent_plot = pg.PlotWidget()
        self.percent_plot.setBackground('w')
        self.percent_plot.setTitle("% от максимальной частоты", color="#2c3e50", size="12pt")
        self.percent_plot.setLabel('left', 'Процент (%)', color="#2c3e50")
        self.percent_plot.setLabel('bottom', 'Время (с)', color="#2c3e50")
        self.percent_plot.showGrid(x=True, y=True, alpha=0.3)
        self.percent_plot.setYRange(0, 110)
        self.percent_curve = self.percent_plot.plot(
            pen=pg.mkPen(color=(241, 196, 15), width=2),
            fillLevel=0,
            brush=pg.mkBrush(241, 196, 15, 50)
        )
        self.percent_plot.plot([0, 100], [100, 100], pen=pg.mkPen(color=(46, 204, 113, 100), width=1, style=Qt.DashLine))
        self.percent_plot.plot([0, 100], [80, 80], pen=pg.mkPen(color=(231, 76, 60, 100), width=1, style=Qt.DashLine))
        graphs_layout.addWidget(self.percent_plot, 0, 1)
        
        # График температуры
        self.temp_plot = pg.PlotWidget()
        self.temp_plot.setBackground('w')
        self.temp_plot.setTitle("Температура процессора", color="#2c3e50", size="12pt")
        self.temp_plot.setLabel('left', 'Температура (°C)', color="#2c3e50")
        self.temp_plot.setLabel('bottom', 'Время (с)', color="#2c3e50")
        self.temp_plot.showGrid(x=True, y=True, alpha=0.3)
        self.temp_plot.setYRange(20, 105)
        self.temp_curve = self.temp_plot.plot(pen=pg.mkPen(color=(231, 76, 60), width=3))
        
        # Линии опасных зон
        self.danger_line1 = self.temp_plot.plot(
            [0, 100], [85, 85],
            pen=pg.mkPen(color=(231, 76, 60, 100), width=1, style=Qt.DashLine)
        )
        self.danger_line2 = self.temp_plot.plot(
            [0, 100], [95, 95],
            pen=pg.mkPen(color=(231, 76, 60, 50), width=1, style=Qt.DashLine)
        )
        
        # Текст предупреждения
        self.temp_text = pg.TextItem("⚠️ ОПАСНАЯ ТЕМПЕРАТУРА!", color=(231, 76, 60), anchor=(0, 0))
        self.temp_text.setPos(1, 87)
        self.temp_text.setVisible(False)
        self.temp_plot.addItem(self.temp_text)
        
        graphs_layout.addWidget(self.temp_plot, 1, 0)
        
        # График загрузки
        self.cpu_plot = pg.PlotWidget()
        self.cpu_plot.setBackground('w')
        self.cpu_plot.setTitle("Загрузка CPU", color="#2c3e50", size="12pt")
        self.cpu_plot.setLabel('left', 'Загрузка (%)', color="#2c3e50")
        self.cpu_plot.setLabel('bottom', 'Время (с)', color="#2c3e50")
        self.cpu_plot.showGrid(x=True, y=True, alpha=0.3)
        self.cpu_plot.setYRange(0, 100)
        self.cpu_curve = self.cpu_plot.plot(
            pen=pg.mkPen(color=(155, 89, 182), width=2),
            fillLevel=0,
            brush=pg.mkBrush(155, 89, 182, 50)
        )
        graphs_layout.addWidget(self.cpu_plot, 1, 1)
        
        main_layout.addWidget(graphs_widget)
        
        # Информация о методе температуры
        method_names = {
            'wmi_perf': 'WMI Performance (точный)',
            'wmi_acpi': 'WMI ACPI (точный)',
            'powershell': 'PowerShell (медленный)',
            'registry': 'Реестр (экспериментальный)',
            'simulation': 'Симуляция (на основе нагрузки)'
        }
        method_name = method_names.get(self.temp_method, 'Неизвестный метод')
        
        temp_info = QLabel(f"📊 Метод температуры: {method_name}")
        temp_info.setStyleSheet("font-size: 11px; color: #7f8c8d; padding: 5px;")
        main_layout.addWidget(temp_info)
        
        # Панель управления
        control_panel = QHBoxLayout()
        
        self.start_btn = QPushButton("▶ СТАРТ")
        self.start_btn.setStyleSheet("""
            QPushButton {
                background-color: #2ecc71;
                color: white;
                border: none;
                padding: 12px 40px;
                font-size: 14px;
                font-weight: bold;
                border-radius: 5px;
            }
            QPushButton:hover { background-color: #27ae60; }
        """)
        self.start_btn.clicked.connect(self.start_test)
        control_panel.addWidget(self.start_btn)
        
        self.stop_btn = QPushButton("⏹ СТОП")
        self.stop_btn.setStyleSheet("""
            QPushButton {
                background-color: #e74c3c;
                color: white;
                border: none;
                padding: 12px 40px;
                font-size: 14px;
                font-weight: bold;
                border-radius: 5px;
            }
            QPushButton:hover { background-color: #c0392b; }
        """)
        self.stop_btn.clicked.connect(self.stop_test)
        self.stop_btn.setEnabled(False)
        control_panel.addWidget(self.stop_btn)
        
        self.clear_btn = QPushButton("🗑 ОЧИСТИТЬ")
        self.clear_btn.setStyleSheet("""
            QPushButton {
                background-color: #95a5a6;
                color: white;
                border: none;
                padding: 12px 30px;
                font-size: 14px;
                font-weight: bold;
                border-radius: 5px;
            }
            QPushButton:hover { background-color: #7f8c8d; }
        """)
        self.clear_btn.clicked.connect(self.clear_data)
        control_panel.addWidget(self.clear_btn)
        
        control_panel.addStretch()
        
        main_layout.addLayout(control_panel)
        
        # Прогресс-бар
        self.progress_bar = QProgressBar()
        self.progress_bar.setStyleSheet("""
            QProgressBar {
                border: 1px solid #bdc3c7;
                border-radius: 5px;
                text-align: center;
                height: 20px;
                font-weight: bold;
            }
            QProgressBar::chunk {
                background-color: #2ecc71;
                border-radius: 5px;
            }
        """)
        self.progress_bar.setValue(0)
        main_layout.addWidget(self.progress_bar)
        
    def update_countdown(self):
        """Обновление таймера обратного отсчета"""
        if not self.running:
            return
            
        elapsed = time.time() - self.test_start_time
        remaining = self.test_duration - elapsed
        
        if self.test_duration > 0:  # Если есть ограничение по времени
            if remaining <= 0:
                self.stop_test()
                QMessageBox.information(self, "Тест завершен", 
                                       f"Тест успешно завершен!\nДлительность: {self.test_duration} секунд")
                return
                
            self.remaining_time = remaining
            self.time_label.setText(f"Осталось: {int(remaining)}с")
            
            # Обновляем прогресс-бар
            progress = int((elapsed / self.test_duration) * 100)
            self.progress_bar.setValue(min(progress, 100))
            
            # Меняем цвет прогресс-бара
            if progress > 80:
                self.progress_bar.setStyleSheet("""
                    QProgressBar::chunk {
                        background-color: #e74c3c;
                        border-radius: 5px;
                    }
                """)
            elif progress > 50:
                self.progress_bar.setStyleSheet("""
                    QProgressBar::chunk {
                        background-color: #f39c12;
                        border-radius: 5px;
                    }
                """)
            else:
                self.progress_bar.setStyleSheet("""
                    QProgressBar::chunk {
                        background-color: #2ecc71;
                        border-radius: 5px;
                    }
                """)
        else:  # Без ограничения
            self.time_label.setText(f"Время: {int(elapsed)}с")
            self.progress_bar.setValue(0)
            self.progress_bar.setFormat("∞ Без ограничения")
        
    @pyqtSlot(dict)
    def update_ui_data(self, data):
        self.cpu_label.setText(f"CPU Загрузка: {data['cpu_percent']:.1f}%")
        self.freq_label.setText(f"Частота: {data['freq']:.0f} MHz")
        self.percent_label.setText(f"% от макс: {data['percent']:.0f}%")
        
        temp = data['temp']
        self.temp_label.setText(f"Температура: {temp:.1f}°C")
        
        # Цвет температуры
        if temp > 85:
            self.temp_label.setStyleSheet("color: #e74c3c; font-weight: bold; background-color: #ffeaa7; border-radius: 5px; padding: 8px 15px;")
            self.temp_text.setVisible(True)
        elif temp > 75:
            self.temp_label.setStyleSheet("color: #f39c12; font-weight: bold; background-color: #fef9e7; border-radius: 5px; padding: 8px 15px;")
            self.temp_text.setVisible(False)
        else:
            self.temp_label.setStyleSheet("color: #2ecc71; font-weight: bold; background-color: #f0faf0; border-radius: 5px; padding: 8px 15px;")
            self.temp_text.setVisible(False)
        
        # Вывод в консоль каждые 10 обновлений
        if self.freq_counter % 10 == 0:
            method_names = {
                'wmi_perf': 'WMI',
                'wmi_acpi': 'ACPI',
                'powershell': 'PS',
                'registry': 'REG',
                'simulation': 'SIM'
            }
            method = method_names.get(self.temp_method, '?')
            
            if self.test_duration > 0:
                remaining = max(0, int(self.remaining_time))
                print(f"📊 {data['freq']} MHz ({data['percent']}%) | 🌡️ {temp:.1f}°C [{method}] | ⏱️ {remaining}с | CPU: {data['cpu_percent']}%")
            else:
                elapsed = int(time.time() - self.test_start_time)
                print(f"📊 {data['freq']} MHz ({data['percent']}%) | 🌡️ {temp:.1f}°C [{method}] | ⏱️ {elapsed}с | CPU: {data['cpu_percent']}%")
        
    def start_test(self):
        if not self.running:
            # Получаем длительность теста
            time_text = self.time_combo.currentText()
            if time_text == "∞ (без ограничения)":
                self.test_duration = 0
            else:
                self.test_duration = int(time_text.split()[0])
            
            self.running = True
            self.test_start_time = time.time()
            self.remaining_time = self.test_duration
            self.status_label.setText("Статус: ТЕСТИРОВАНИЕ...")
            self.status_label.setStyleSheet("color: #27ae60;")
            self.start_btn.setEnabled(False)
            self.stop_btn.setEnabled(True)
            self.force_stop_btn.setEnabled(True)
            self.time_combo.setEnabled(False)
            
            # Настройка прогресс-бара
            if self.test_duration > 0:
                self.progress_bar.setFormat("%p%")
                self.progress_bar.setValue(0)
            else:
                self.progress_bar.setFormat("∞ Без ограничения")
                self.progress_bar.setValue(0)
            
            # Запускаем таймер обратного отсчета
            self.countdown_timer.start(1000)
            
            self.start_cpu_load()
            
            self.test_thread = threading.Thread(target=self.run_test)
            self.test_thread.daemon = True
            self.test_thread.start()
            
    def stop_test(self):
        if self.running:
            self.running = False
            self.status_label.setText("Статус: ОСТАНОВЛЕН")
            self.status_label.setStyleSheet("color: #e74c3c;")
            self.start_btn.setEnabled(True)
            self.stop_btn.setEnabled(False)
            self.force_stop_btn.setEnabled(False)
            self.time_combo.setEnabled(True)
            self.countdown_timer.stop()
            self.progress_bar.setValue(0)
            
            if self.test_duration > 0:
                self.time_label.setText("Осталось: 0с")
            else:
                elapsed = int(time.time() - self.test_start_time)
                self.time_label.setText(f"Время: {elapsed}с")
            
            self.stop_cpu_load()
        
    def start_cpu_load(self):
        cpu_count = multiprocessing.cpu_count()
        self.load_processes = []
        for i in range(cpu_count):
            p = multiprocessing.Process(target=self.cpu_stress)
            p.start()
            self.load_processes.append(p)
            
    def stop_cpu_load(self):
        for p in self.load_processes:
            if p.is_alive():
                p.terminate()
                p.join(timeout=1)
        self.load_processes = []
        
    @staticmethod
    def cpu_stress():
        import numpy as np
        while True:
            for i in range(100000):
                x = np.sin(i * 0.1) * np.cos(i * 0.05) 
                y = np.sqrt(abs(x) + 1) 
                z = np.log(abs(x) + 0.001)
                result = (x * y * z) / (np.sin(x + y) + 0.001)
                if i % 1000 == 0:
                    matrix = np.random.rand(20, 20)
                    np.linalg.det(matrix)
                    np.linalg.eigvals(matrix)
                    
    def run_test(self):
        last_update = time.time()
        
        while self.running:
            try:
                current_time = time.time()
                
                freq, percent = self.get_cpu_data()
                temp = self.get_real_temperature()
                cpu_percent = psutil.cpu_percent(interval=0.05)
                
                if current_time - last_update >= 0.3:
                    self.test_time += 0.3
                    self.cpu_freq_history.append(freq)
                    self.freq_percent_history.append(percent)
                    self.temp_history.append(temp)
                    self.cpu_usage_history.append(cpu_percent)
                    self.time_history.append(self.test_time)
                    
                    data = {
                        'freq': freq,
                        'percent': percent,
                        'temp': temp,
                        'cpu_percent': cpu_percent,
                        'test_time': self.test_time
                    }
                    self.update_signal.emit(data)
                    
                    last_update = current_time
                
                time.sleep(0.01)
            except Exception as e:
                print(f"❌ Ошибка: {e}")
                
    def update_plots(self):
        try:
            if len(self.time_history) > 0:
                x_range = [max(0, self.test_time - 10), max(10, self.test_time + 1)]
                
                self.freq_curve.setData(self.time_history, self.cpu_freq_history)
                self.freq_plot.setXRange(x_range[0], x_range[1])
                self.base_line.setData(x_range, [self.base_freq, self.base_freq])
                
                if self.freq_percent_history:
                    self.percent_curve.setData(self.time_history, self.freq_percent_history)
                    self.percent_plot.setXRange(x_range[0], x_range[1])
                
                if self.temp_history:
                    self.temp_curve.setData(self.time_history, self.temp_history)
                    self.temp_plot.setXRange(x_range[0], x_range[1])
                    self.danger_line1.setData(x_range, [85, 85])
                    self.danger_line2.setData(x_range, [95, 95])
                
                if self.cpu_usage_history:
                    self.cpu_curve.setData(self.time_history, self.cpu_usage_history)
                    self.cpu_plot.setXRange(x_range[0], x_range[1])
                    
        except Exception as e:
            print(f"❌ Ошибка обновления графиков: {e}")
            
    def clear_data(self):
        self.cpu_freq_history = []
        self.freq_percent_history = []
        self.temp_history = []
        self.time_history = []
        self.cpu_usage_history = []
        self.test_time = 0
        self.progress_bar.setValue(0)
        self.time_label.setText("Осталось: 0с")
        
        self.freq_curve.setData([], [])
        self.percent_curve.setData([], [])
        self.temp_curve.setData([], [])
        self.cpu_curve.setData([], [])
        
    def closeEvent(self, event):
        self.stop_cpu_load()
        event.accept()

def main():
    app = QApplication(sys.argv)
    app.setStyle('Fusion')
    
    window = ThrottlingTest()
    window.show()
    sys.exit(app.exec_())

if __name__ == "__main__":
    multiprocessing.freeze_support()
    main()