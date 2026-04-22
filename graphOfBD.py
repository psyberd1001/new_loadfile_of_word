import sys
import threading
import time
import random
from datetime import datetime
from datetime import timedelta
from io import BytesIO
import psycopg2
from psycopg2 import extras
import contextlib
import tkinter as tk
from tkinter import ttk, messagebox
import json
import os
from PyQt5.QtWidgets import (
    QApplication, QMainWindow, QPushButton, QVBoxLayout, QWidget,
    QFileDialog, QMessageBox, QLabel, QSizePolicy, QHBoxLayout, QGridLayout, QSizePolicy, QDialog, QComboBox,
    QDoubleSpinBox, QSpinBox, QFormLayout, QLineEdit, QDialogButtonBox, QMessageBox, QTextEdit, QScrollArea
)
from PyQt5.QtWidgets import QMenuBar, QMenu, QAction, QFrame
from PyQt5.QtWidgets import QTableWidget
from PyQt5.QtCore import QThread, pyqtSignal, Qt, QTimer, QBuffer, QByteArray, QSize, QDateTime, QObject, pyqtSlot
from PyQt5.QtWidgets import QTableWidgetItem
import pyqtgraph as pg
from PyQt5 import QtGui
from PyQt5.QtGui import QFont, QColor, QPen, QIcon
from pyqtgraph.exporters import ImageExporter
from docx import Document
import openpyxl
from openpyxl import load_workbook
from PIL import Image
import io
import uuid
import tempfile
import numpy as np
import pymodbus
from pymodbus.client.serial import ModbusSerialClient as ModbusClient
# --- Работа с БД ---


if getattr(sys, 'frozen', False):
    # Приложение запущено как исполняемый файл (упаковано PyInstaller)
    # BASE_DIR будет директорией, где находится исполняемый файл.
    BASE_DIR = os.path.dirname(sys.executable)
else:
    # Приложение запущено как скрипт Python
    # BASE_DIR будет директорией, где находится данный скрипт.
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))

# Директория для данных приложения (например, "data" или "sessions_data" рядом с исполняемым файлом)
SESSIONS_DATA_DIR = os.path.join(BASE_DIR, 'sessions_data')
GRAPHIC_DIR = os.path.join(BASE_DIR, 'График') # Уточните, где должен быть график

# --- Функции для создания директорий и файлов ---

def ensure_dir_exists(dir_path):
    """Создает директорию, если она не существует."""
    if not os.path.exists(dir_path):
        try:
            os.makedirs(dir_path)
            print(f"Директория создана: {dir_path}")
        except OSError as e:
            print(f"Ошибка при создании директории {dir_path}: {e}")
            # Можно добавить более серьезную обработку ошибки, если директория критична

def ensure_file_exists(file_path, default_content=None):
    """
    Проверяет существование файла. Если файла нет, создает его
    с указанным содержимым (по умолчанию пустой JSON {}).
    """
    ensure_dir_exists(os.path.dirname(file_path)) # Убеждаемся, что родительская директория существует
    if not os.path.exists(file_path):
        try:
            with open(file_path, 'w', encoding='utf-8') as f:
                if default_content is None:
                    # По умолчанию создаем пустой JSON объект
                    json.dump({}, f, ensure_ascii=False, indent=4)
                else:
                    json.dump(default_content, f, ensure_ascii=False, indent=4)
            print(f"Файл создан: {file_path}")
        except IOError as e:
            print(f"Ошибка при создании файла {file_path}: {e}")
            # Можно добавить более серьезную обработку ошибки

# --- Переопределяем ваши переменные с использованием относительных путей ---

# Убедитесь, что BASE_PATH и BASE_PATH2 теперь указывают на поддиректории внутри BASE_DIR
# Если BASE_PATH - это директория для данных, то:
BASE_PATH = os.path.join(BASE_DIR, 'sessions_data') # Пример: папка 'sessions_data' рядом с exe

# Если BASE_PATH2 - это директория для графики (где лежит .ico файл), то:
GRAPHIC_DIR_FOR_ICO = os.path.join(BASE_DIR, 'График') # Пример: папка 'График' рядом с exe
BASE_PATH2 = GRAPHIC_DIR_FOR_ICO # Теперь BASE_PATH2 это директория

# Пути к файлам, обновленные для использования новой структуры
# Важно: ICON_APP_PATH в вашем случае указывал на JSON, но в коде используется как путь к .ico.
# Исправим на создание .ico файла, если нужно, или используйте путь к существующему .ico
# Если .ico файл должен быть в папке 'График':
ICON_APP_PATH = os.path.join(GRAPHIC_DIR_FOR_ICO, 'final_app.ico') # Предполагаем, что .ico файл называется final_app.ico

# Файлы JSON
SAVED_PARAMS_FILE = os.path.join(BASE_PATH, 'saved_params.json')
ACTIVE_PROFILE_FILE = os.path.join(BASE_PATH, 'active_profile.json')
COMMON_FILE_PATH2 = os.path.join(BASE_PATH, 'common.json') # Дублирует SAVED_PARAMS_FILE
ACTIVE_PROFILE_PATH = os.path.join(BASE_PATH, 'active_profile.json') # Дублирует ACTIVE_PROFILE_FILE
REGISTERS_FILE = os.path.join(BASE_PATH, 'registers.json')
LOG_FILE_NAME = os.path.join(BASE_PATH, "app_log.json")
CONFIG_FILENAME = os.path.join(BASE_PATH, "modbus.json")
DATA_JSON_FILE = os.path.join(BASE_PATH, "data_file_on.json")

# --- Инициализация файлов при запуске приложения ---

# Функция, которую нужно вызвать один раз при старте вашего приложения
def initialize_app_files():
    """
    Проверяет и создает необходимые директории и файлы JSON.
    """
    print(f"Инициализация файлов в базовой директории: {BASE_DIR}")

    # Убедимся, что директория для данных существует
    ensure_dir_exists(BASE_PATH)

    # Убедимся, что директория для графических ресурсов существует
    ensure_dir_exists(GRAPHIC_DIR_FOR_ICO)

    # Создаем файлы JSON, если они не существуют, с пустым содержимым по умолчанию
    ensure_file_exists(SAVED_PARAMS_FILE)
    ensure_file_exists(ACTIVE_PROFILE_FILE)
    ensure_file_exists(REGISTERS_FILE)
    ensure_file_exists(LOG_FILE_NAME)

    # Для .ico файла - если он должен быть создан, а не просто присутствовать:
    # if not os.path.exists(ICO_FILE_PATH):
    #     print(f"Файл иконки {ICO_FILE_PATH} не найден. Возможно, его нужно скопировать.")
    #     # Здесь можно добавить логику копирования .ico файла из ресурсов, если он включен в сборку


def list_serial_ports():
    try:
        from serial.tools import list_ports
        return [p.device for p in list_ports.comports()]
    except Exception: return []

class ConnectionSettingsDialog(QDialog):
    config_applied = pyqtSignal(dict)

    def __init__(self, current_config=None, parent=None):

        super().__init__(parent)
        self.setWindowTitle("Настройки Modbus RTU")
        self.resize(420, 420)

        self.layout = QVBoxLayout(self)

        # Порты
        port_layout = QHBoxLayout()
        port_label = QLabel("Порт:")
        self.port_cb = QComboBox()
        self.refresh_ports_btn = QPushButton("Обновить порты")
        self.refresh_ports_btn.clicked.connect(self.populate_ports)

        port_layout.addWidget(port_label)
        port_layout.addWidget(self.port_cb)
        port_layout.addWidget(self.refresh_ports_btn)
        self.layout.addLayout(port_layout)

        # Тип соединения (framer)
        self.framer_cb = QComboBox()
        self.framer_cb.addItems(['rtu', 'ascii'])
        self.layout.addWidget(QLabel("Тип соединения:"))
        self.layout.addWidget(self.framer_cb)

        # Baudrate
        self.baud_cb = QComboBox()
        self.baud_cb.addItems(['9600', '19200', '38400', '57600', '115200'])
        self.layout.addWidget(QLabel("Скорость (baudrate):"))
        self.layout.addWidget(self.baud_cb)

        # Паритет
        self.parity_cb = QComboBox()
        self.parity_cb.addItems(['N', 'E', 'O'])
        self.layout.addWidget(QLabel("Паритет:"))
        self.layout.addWidget(self.parity_cb)

        # Stop bits
        self.stopbits_cb = QComboBox()
        self.stopbits_cb.addItems(['1', '2'])
        self.layout.addWidget(QLabel("Stop bits:"))
        self.layout.addWidget(self.stopbits_cb)

        # Byte size
        self.bytesize_cb = QComboBox()
        self.bytesize_cb.addItems(['7', '8'])
        self.layout.addWidget(QLabel("Byte size:"))
        self.layout.addWidget(self.bytesize_cb)

        # Timeout
        self.timeout_sb = QDoubleSpinBox()
        self.timeout_sb.setDecimals(1)
        self.timeout_sb.setRange(0.1, 5.0)
        self.timeout_sb.setSingleStep(0.1)
        self.timeout_sb.setValue(1.0)
        self.layout.addWidget(QLabel("Timeout (s):"))
        self.layout.addWidget(self.timeout_sb)

        # Device ID
        self.device_id_sb = QSpinBox()
        self.device_id_sb.setRange(1, 247)
        self.device_id_sb.setValue(5)
        self.layout.addWidget(QLabel("Device ID:"))
        self.layout.addWidget(self.device_id_sb)

        # Кнопки
        btn_layout = QHBoxLayout()
        self.ok_btn = QPushButton("Применить")
        self.cancel_btn = QPushButton("Отмена")
        btn_layout.addWidget(self.ok_btn)
        btn_layout.addWidget(self.cancel_btn)
        self.layout.addLayout(btn_layout)

        self.ok_btn.clicked.connect(self.apply)
        self.cancel_btn.clicked.connect(self.reject)

        self.populate_ports()

        # Загружаем существующую конфигурацию из файла при инициализации,
        # если current_config не передан явно (или он пустой)
        if current_config:
            self.load_config(current_config)
        else:
            loaded_config = self.load_config_from_file()
            if loaded_config:
                self.load_config(loaded_config)

    def populate_ports(self):
        self.port_cb.clear()
        ports = list_serial_ports()
        if not ports:
            self.port_cb.addItem("Нет доступных портов")
            self.port_cb.setEnabled(False)
        else:
            self.port_cb.addItems(ports)
            self.port_cb.setEnabled(True)

    def load_config(self, cfg):
        port = cfg.get('port')
        if port:
            idx = self.port_cb.findText(port)
            if idx >= 0:
                self.port_cb.setCurrentIndex(idx)
        self.framer_cb.setCurrentText(cfg.get('framer', 'rtu'))
        self.baud_cb.setCurrentText(str(cfg.get('baudrate', 9600)))
        self.parity_cb.setCurrentText(cfg.get('parity', 'E'))
        self.stopbits_cb.setCurrentText(str(cfg.get('stopbits', 1)))
        self.bytesize_cb.setCurrentText(str(cfg.get('bytesize', 8)))
        self.timeout_sb.setValue(cfg.get('timeout', 1.0))
        self.device_id_sb.setValue(cfg.get('device_id', 5))

    def save_config_to_file(self, config_data):
        """Сохраняет переданные настройки Modbus в JSON-файл."""
        try:
            with open(CONFIG_FILENAME, 'w', encoding='utf-8') as f:
                json.dump(config_data, f, indent=4)
            print(f"Настройки Modbus сохранены в {CONFIG_FILENAME}")
        except IOError as e:
            print(f"Ошибка при сохранении файла конфигурации: {e}")

    def load_config_from_file(self):
        """Загружает настройки Modbus из JSON-файла."""
        if os.path.exists(CONFIG_FILENAME):
            try:
                with open(CONFIG_FILENAME, 'r', encoding='utf-8') as f:
                    config_data = json.load(f)
                print(f"Настройки Modbus загружены из {CONFIG_FILENAME}")
                return config_data
            except (IOError, json.JSONDecodeError) as e:
                print(f"Ошибка при загрузке файла конфигурации: {e}")
        return None  # Если файла нет или произошла ошибка

    def apply(self):
        if self.port_cb.currentIndex() == -1 or self.port_cb.currentText() == "Нет доступных портов":
            # Можно показать сообщение об ошибке
            print("Ошибка: Нет выбранного порта или порты недоступны.")
            return

        cfg = {
            'port': self.port_cb.currentText(),
            'framer': self.framer_cb.currentText(),
            'baudrate': int(self.baud_cb.currentText()),
            'parity': self.parity_cb.currentText(),
            'stopbits': int(self.stopbits_cb.currentText()),
            'bytesize': int(self.bytesize_cb.currentText()),
            'timeout': float(self.timeout_sb.value()),
            'device_id': int(self.device_id_sb.value())
        }

        # Сохраняем конфигурацию в файл
        self.save_config_to_file(cfg)

        self.config_applied.emit(cfg)
        self.accept()

import threading

DEFAULT_DEVICE_ID = 5

class ModbusClientSingleton:
    _instance = None
    _lock = threading.Lock()

    def __new__(cls, *args, **kwargs):
        with cls._lock:
            if cls._instance is None:
                cls._instance = super().__new__(cls)
                cls._instance._init()  # Инициализация только при первом создании
        return cls._instance

    def _init(self):
        """
        Инициализация атрибутов экземпляра.
        Здесь же загружаем конфигурацию из файла, если она есть.
        """
        self._client = None
        self._connected = False
        self._config = {}  # Инициализируем пустой конфиг

        # Попытка загрузить конфигурацию из файла при создании синглтона
        loaded_config = self._load_config_from_file()
        if loaded_config:
            self._config.update(loaded_config)  # Обновляем конфиг загруженными данными

        self.device_id = self._config.get('device_id',
                                          DEFAULT_DEVICE_ID)  # Присваиваем ID устройства из конфига или дефолтное

    def _load_config_from_file(self):
        """Приватный метод для загрузки настроек Modbus из JSON-файла."""
        if os.path.exists(CONFIG_FILENAME):
            try:
                with open(CONFIG_FILENAME, 'r', encoding='utf-8') as f:
                    config_data = json.load(f)
                # print(f"ModbusSingleton: Настройки Modbus загружены из {self.CONFIG_FILENAME}.")
                return config_data
            except (IOError, json.JSONDecodeError) as e:
                print(f"ModbusSingleton: Ошибка при загрузке файла конфигурации '{CONFIG_FILENAME}': {e}")
        # else:
        # print(f"ModbusSingleton: Файл конфигурации '{self.CONFIG_FILENAME}' не найден. Использование настроек по умолчанию.")
        return None  # Если файла нет или произошла ошибка

    def configure(self, **cfg):
        """
        Конфигурирует клиент Modbus.
        Принимает новую конфигурацию, которая перезаписывает/дополняет текущую.
        """
        if self._connected:
            print("ModbusSingleton: Disconnecting existing Modbus client before reconfiguring.")
            self.disconnect()

        # Обновляем текущую конфигурацию новыми параметрами
        self._config.update(cfg)

        # Если в cfg был 'method', то он переопределит наш 'framer',
        # но поскольку мы сейчас везде используем 'framer', это не страшно.
        # Просто нужно убедиться, что пользователь всегда передает 'framer' или 'method'
        # и он будет переименован в 'framer' если вдруг придет 'method' (маловероятно теперь)
        if 'method' in self._config:
            self._config['framer'] = self._config.pop('method')
            print(
                "ModbusSingleton: Warning: 'method' key found in config, renamed to 'framer' for client initialization.")

        self.device_id = self._config.get('device_id',
                                          DEFAULT_DEVICE_ID)  # Устанавливаем device_id из обновлённого конфига
        print(f"ModbusSingleton configured with: {self._config}, Device ID: {self.device_id}")

    def get_config(self):  # Исправлено: self.self на self
        """Возвращает текущую конфигурацию."""
        return self._config

    def connect(self):
        """Устанавливает соединение с Modbus устройством."""
        port = self._config.get('port')
        if not port:
            print("ModbusSingleton connect error: Port is not specified in configuration.")
            return False

        # Параметры соединения из конфигурации
        framer = self._config.get('framer', 'rtu')  # По умолчанию RTU
        baudrate = self._config.get('baudrate', 9600)
        parity = self._config.get('parity', 'N')
        stopbits = self._config.get('stopbits', 1)
        bytesize = self._config.get('bytesize', 8)
        timeout = self._config.get('timeout', 1.0)

        # device_id не используется напрямую в инициализации клиента ModbusSerialClient,
        # а передается в запросах.

        # Дополнительная проверка на framer
        if framer not in ['rtu', 'ascii']:
            print(f"ModbusSingleton connect error: Invalid framer type '{framer}'. Must be 'rtu' or 'ascii'.")
            return False

        try:
            # Инициализация клиента Modbus
            self._client = ModbusClient(
                framer=framer,  # Используем framer для ModbusSerialClient
                port=port,
                baudrate=baudrate,
                parity=parity,
                stopbits=stopbits,
                bytesize=bytesize,
                timeout=timeout
            )
            # Попытка установить соединение
            self._connected = self._client.connect()
            if not self._connected:
                print(f"ModbusSingleton connect error: Failed to establish connection to {port}.")
                self._client = None  # Сбрасываем клиент при ошибке
            else:
                print(f"ModbusSingleton successfully connected to {port} (Device ID: {self.device_id})")
        except ImportError:
            print("Error: pymodbus library not found. Please install it: pip install pymodbus")
            self._connected = False
        except Exception as e:
            print(f"ModbusSingleton connect error: An unexpected error occurred - {e}. Config: {self._config}")
            self._client = None
            self._connected = False
        return self._connected

    def disconnect(self):
        """Закрывает соединение Modbus."""
        try:
            if self._client:
                self._client.close()
                print("Modbus client disconnected.")
        except Exception as e:
            print(f"ModbusSingleton disconnect error: {e}")
        finally:
            self._client = None
            self._connected = False

    def is_connected(self):
        """Проверяет, активно ли соединение."""
        return self._connected

    def get_client(self):
        """Возвращает активный клиент Modbus или None, если не подключено."""
        if self._client and self._connected:
            return self._client
        elif self.connect():  # Пытаемся переподключиться, если соединение потеряно
            return self._client
        else:
            return None

    # --- Обновленный внутренний метод для выполнения запросов Modbus ---
    def _execute_modbus_request(self, func_name, address, count_or_value, device_id=None,
                                reg_type="read_holding_registers"):
        """
        Внутренний метод для выполнения запросов Modbus с обработкой ошибок.
        func_name: название метода клиента pymodbus (например, 'read_holding_registers').
        count_or_value: для чтения - count, для записи одного регистра - value.
        """
        current_client = self.get_client()
        if current_client is None:
            print("Modbus error: Client is not available or not connected.")
            return None

        current_device_id = device_id if device_id is not None else self.device_id
        if current_device_id is None:
            print("Modbus error: Device ID is not specified.")
            return None

        try:
            if isinstance(address, str):
                address = int(address)
            if not isinstance(address, int) or address < 0:  # Адрес может быть 0
                raise ValueError(f"Invalid address value: {address}. Address must be a non-negative integer.")
        except (ValueError, TypeError) as e:
            print(f"Modbus error: Invalid address format '{address}'. {e}")
            return None

        try:
            # Получаем функцию клиента по имени
            modbus_func = getattr(current_client, func_name)

            if reg_type.startswith("read_"):
                # Для всех функций чтения (read_holding_registers, read_input_registers, read_coils, read_discrete_inputs)
                # count_or_value - это 'count'
                response = modbus_func(address, count=1, device_id=current_device_id)
            elif reg_type == "write_register":
                # Для записи одного регистра, count_or_value - это 'value'
                response = modbus_func(address, count_or_value, device_id=current_device_id)
            elif reg_type == "write_registers":
                # Для записи нескольких регистров, count_or_value - это список 'values'
                response = modbus_func(address, count_or_value, device_id=current_device_id)
            elif reg_type == "write_coil":
                # Для записи одной катушки, count_or_value - это 'value' (True/False)
                response = modbus_func(address, count_or_value, device_id=current_device_id)
            elif reg_type == "write_coils":
                # Для записи нескольких катушек, count_or_value - это список 'values' (True/False)
                response = modbus_func(address, count_or_value, device_id=current_device_id)
            else:
                raise NotImplementedError(f"Modbus request type '{reg_type}' not handled in _execute_modbus_request.")

            if response.isError():
                print(
                    f"Modbus error: Operation '{func_name}' failed at address {address} (Device ID: {current_device_id}). Response: {response}")
                return None
            else:
                return response

        except AttributeError:
            print(f"Modbus error: Client has no method '{func_name}'. Check pymodbus version and client type.")
            return None
        except Exception as e:
            print(
                f"Modbus exception: An error occurred during '{func_name}' at address {address} (Device ID: {current_device_id}). {e}")
            self.disconnect()  # При ошибке сбрасываем соединение
            return None

    # --- Обертки для операций Modbus ---

    def read_holding_registers(self, address, count=1, device_id=None):
        """Обертка для чтения Holding Registers."""
        response = self._execute_modbus_request(
            'read_holding_registers', address, count, device_id, reg_type="read_holding_registers"
        )
        return response.registers if response else None

    def read_input_registers(self, address, count=1, device_id=None):
        """Обертка для чтения Input Registers."""
        response = self._execute_modbus_request(
            'read_input_registers', address, count, device_id, reg_type="read_input_registers"
        )
        return response.registers if response else None

    def read_discrete_inputs(self, address, count=1, device_id=None):
        """Обертка для чтения Discrete Inputs."""
        response = self._execute_modbus_request(
            'read_discrete_inputs', address, count, device_id, reg_type="read_discrete_inputs"
        )
        return response.bits if response else None

    def read_coils(self, address, count=1, device_id=None):
        """Обертка для чтения Coils."""
        response = self._execute_modbus_request(
            'read_coils', address, count, device_id, reg_type="read_coils"
        )
        return response.bits if response else None

    def write_register(self, address, value, device_id=None):
        """Обертка для записи одного Holding Register."""
        # Валидация значения для записи
        try:
            if not isinstance(value, int) or not (0 <= value <= 65535):
                raise ValueError(f"Invalid register value: {value}. Must be an integer between 0 and 65535.")
        except (ValueError, TypeError) as e:
            print(f"Modbus error: Invalid value format for write_register '{value}'. {e}")
            return None

        response = self._execute_modbus_request(
            'write_register', address, value, device_id, reg_type="write_register"
        )
        # response будет объектом WriteSingleRegisterResponse
        return response.isError() == False if response else False

    def write_registers(self, address, values, device_id=None):
        """Обертка для записи нескольких Holding Registers."""
        if not isinstance(values, list) or not all(isinstance(v, int) and 0 <= v <= 65535 for v in values):
            print("Modbus error: 'values' must be a list of integers (0-65535) for write_registers.")
            return None

        response = self._execute_modbus_request(
            'write_registers', address, values, device_id, reg_type="write_registers"
        )
        # response будет объектом WriteMultipleRegistersResponse
        return response.isError() == False if response else False

    def write_coil(self, address, value: bool, device_id=None):
        """Обертка для записи одной Coil (True/False)."""
        if not isinstance(value, bool):
            print("Modbus error: 'value' must be a boolean (True/False) for write_coil.")
            return None

        response = self._execute_modbus_request(
            'write_coil', address, value, device_id, reg_type="write_coil"
        )
        # response будет объектом WriteSingleCoilResponse
        return response.isError() == False if response else False

    def write_coils(self, address, values: list[bool], device_id=None):
        """Обертка для записи нескольких Coils (список True/False)."""
        if not isinstance(values, list) or not all(isinstance(v, bool) for v in values):
            print("Modbus error: 'values' must be a list of booleans for write_coils.")
            return None

        response = self._execute_modbus_request(
            'write_coils', address, values, device_id, reg_type="write_coils"
        )
        # response будет объектом WriteMultipleCoilsResponse
        return response.isError() == False if response else False

class LogWindow(QDialog):
    # Ключ для сеанса без сессии (например, системные сообщения, старт/стоп приложения)
    NO_SESSION_KEY = "system"

    def __init__(self, parent=None, log_file="app_log.json"):
        super().__init__(parent)
        self.setWindowTitle("Журнал действий")
        self.setMinimumSize(QSize(600, 400))
        self.setWindowFlag(Qt.WindowMaximizeButtonHint, True)
        self.setWindowFlag(Qt.WindowMinimizeButtonHint, True)

        self.log_file = log_file
        self.all_log_data = {}  # Словарь: {session_key: [log_entry1, log_entry2, ...]}
        self.current_session_key = self.NO_SESSION_KEY  # Текущий выбранный сеанс

        self.auto_save_timer = QTimer(self)
        self.auto_save_interval = 30000  # 30 секунд

        # --- Основной Layout ---
        main_layout = QVBoxLayout()

        # --- Комбобокс для выбора сеанса ---
        session_layout = QHBoxLayout()
        session_label = QLabel("Выберите сеанс:")
        session_label.setStyleSheet("font-weight: bold;")
        self.session_combo = QComboBox()
        self.session_combo.setMinimumWidth(200)
        self.session_combo.currentIndexChanged.connect(self.on_session_changed)

        session_layout.addWidget(session_label)
        session_layout.addWidget(self.session_combo)
        session_layout.addStretch()  # Растягиваем, чтобы комбобокс был слева
        main_layout.addLayout(session_layout)

        # --- Поле для отображения логов ---
        self.log_display = QTextEdit()
        self.log_display.setReadOnly(True)
        log_font = QFont("Consolas", 10)
        self.log_display.setFont(log_font)
        self.log_display.setStyleSheet("background-color: #f0f0f0; color: #333; border: 1px solid #ccc;")
        main_layout.addWidget(self.log_display)

        # --- Кнопки управления ---
        button_layout = QHBoxLayout()
        self.clear_log_action = QPushButton("Очистить лог")
        self.clear_log_action.setFixedSize(100, 30)
        self.clear_log_action.setStyleSheet("background-color: #e0e0e0; color: #555;")
        self.clear_log_action.clicked.connect(self.clear_log)
        button_layout.addWidget(self.clear_log_action, 0, Qt.AlignLeft)

        close_button = QPushButton("Закрыть")
        close_button.setFixedSize(80, 30)
        close_button.setStyleSheet("background-color: #ddd; color: black; font-weight: bold;")
        close_button.clicked.connect(self.close)
        button_layout.addWidget(close_button, 0, Qt.AlignRight)

        main_layout.addLayout(button_layout)
        self.setLayout(main_layout)

        # --- Инициализация ---
        self.load_log()
        self.update_session_combo()  # Заполняем комбобокс сеансами

        self.auto_save_timer.timeout.connect(self.save_log)
        self.auto_save_timer.start(self.auto_save_interval)

    def get_current_session_key(self):
        """Возвращает текущий ключ сеанса из комбобокса."""
        if self.session_combo.currentIndex() == -1:
            return self.NO_SESSION_KEY
        return self.session_combo.currentData()  # Получаем ключ, сохраненный как data

    def log_message(self, message, level="INFO", context="Unknown", session_key=None):
        """
        Добавляет сообщение в лог.
        session_key: Ключ сеанса, к которому относится сообщение. Если None, используется NO_SESSION_KEY.
        """
        now = QDateTime.currentDateTime()
        timestamp = now.toString("yyyy-MM-dd hh:mm:ss.zzz")

        # Определяем ключ сеанса
        if session_key is None:
            session_key = self.NO_SESSION_KEY

        log_entry = {
            "timestamp": timestamp,
            "level": level,
            "context": context,
            "message": message
        }

        # Добавляем запись в словарь all_log_data
        if session_key not in self.all_log_data:
            self.all_log_data[session_key] = []
            # Если это новый сеанс, обновляем комбобокс
            if session_key != self.NO_SESSION_KEY and session_key not in [self.session_combo.itemData(i) for i in
                                                                          range(self.session_combo.count())]:
                self.session_combo.addItem(session_key, session_key)  # Добавляем как текст и как data

        self.all_log_data[session_key].append(log_entry)

        # Отображаем, только если это текущий выбранный сеанс
        if session_key == self.get_current_session_key():
            formatted_message = f"[{timestamp}] [{level}] [{context}] {message}\n"
            self.log_display.insertPlainText(formatted_message)
            self.log_display.ensureCursorVisible()

    def load_log(self):
        """Загружает логи из JSON файла."""
        try:
            with open(self.log_file, 'r', encoding='utf-8') as f:
                loaded_data = json.load(f)
                if isinstance(loaded_data, dict):
                    self.all_log_data = loaded_data
                    self.log_message("Лог успешно загружен из файла.", level="SYSTEM", context="LogWindow")
                else:
                    self.log_message(f"Ошибка: Файл лога '{self.log_file}' имеет неверный формат (ожидается словарь).",
                                     level="ERROR", context="LogWindow")
                    self.all_log_data = {self.NO_SESSION_KEY: []}  # Начинаем с пустого словаря
        except FileNotFoundError:
            self.log_message(f"Файл лога '{self.log_file}' не найден. Будет создан новый.", level="INFO",
                             context="LogWindow")
            self.all_log_data = {self.NO_SESSION_KEY: []}  # Начинаем с пустого словаря
        except json.JSONDecodeError:
            self.log_message(f"Ошибка: Не удалось декодировать JSON из файла лога '{self.log_file}'.", level="ERROR",
                             context="LogWindow")
            self.all_log_data = {self.NO_SESSION_KEY: []}  # Начинаем с пустого словаря
        except Exception as e:
            self.log_message(f"Неизвестная ошибка при загрузке лога: {e}", level="ERROR", context="LogWindow")
            self.all_log_data = {self.NO_SESSION_KEY: []}

    def save_log(self):
        """Сохраняет текущие логи в JSON файл."""
        try:
            with open(self.log_file, 'w', encoding='utf-8') as f:
                json.dump(self.all_log_data, f, indent=4, ensure_ascii=False)
            # print(f"Log saved successfully to {self.log_file}") # Для отладки
            return True
        except IOError as e:
            print(f"Error saving log to {self.log_file}: {e}")
            self.log_message(f"Ошибка записи лога в файл '{self.log_file}': {e}", level="ERROR", context="LogWindow")
            return False
        except Exception as e:
            print(f"Unexpected error saving log: {e}")
            self.log_message(f"Неизвестная ошибка при сохранении лога: {e}", level="ERROR", context="LogWindow")
            return False

    def clear_log(self):
        """Очищает лог (в памяти, отображении, файле)."""
        self.log_display.clear()
        self.all_log_data = {self.NO_SESSION_KEY: []}  # Очищаем все сеансы
        self.session_combo.clear()  # Очищаем комбобокс
        self.session_combo.addItem(self.NO_SESSION_KEY, self.NO_SESSION_KEY)  # Добавляем системный сеанс
        self.current_session_key = self.NO_SESSION_KEY
        self.log_message("Лог был полностью очищен.", level="SYSTEM", context="LogWindow")
        # Сохраняем пустой лог сразу
        self.save_log()

    def on_session_changed(self, index):
        """Обработчик смены выбранного сеанса в комбобоксе."""
        if index == -1:  # Если комбобокс пуст (не должно произойти после добавления NO_SESSION_KEY)
            self.current_session_key = self.NO_SESSION_KEY
        else:
            # Получаем ключ сеанса, который был сохранен как data для элемента комбобокса
            self.current_session_key = self.session_combo.currentData()

        self.display_current_session_logs()

    def display_current_session_logs(self):
        """Отображает логи для текущего выбранного сеанса."""
        self.log_display.clear()  # Очищаем текущий текст
        if self.current_session_key in self.all_log_data:
            logs_for_session = self.all_log_data[self.current_session_key]
            for entry in logs_for_session:
                ts = entry.get("timestamp", "----")
                lvl = entry.get("level", "INFO")
                ctx = entry.get("context", "Unknown")
                msg = entry.get("message", "Error loading message")
                formatted_message = f"[{ts}] [{lvl}] [{ctx}] {msg}\n"
                self.log_display.insertPlainText(formatted_message)
        self.log_display.ensureCursorVisible()

    def update_session_combo(self):
        """Обновляет список сеансов в комбобоксе."""
        self.session_combo.blockSignals(True)  # Блокируем сигнал, чтобы не вызвать on_session_changed
        self.session_combo.clear()
        self.session_combo.addItem(self.NO_SESSION_KEY, self.NO_SESSION_KEY)  # Всегда добавляем системный сеанс

        # Сортируем ключи сеансов (кроме системного) для порядка
        session_keys = sorted([key for key in self.all_log_data.keys() if key != self.NO_SESSION_KEY])

        # Добавляем остальные сеансы
        for key in session_keys:
            self.session_combo.addItem(key, key)  # Текст и data одинаковые

        # Устанавливаем выбранный сеанс (если он есть), иначе системный
        if self.current_session_key in session_keys or self.current_session_key == self.NO_SESSION_KEY:
            # Ищем индекс по data
            index = self.session_combo.findData(self.current_session_key)
            if index != -1:
                self.session_combo.setCurrentIndex(index)
            else:  # Если вдруг не нашли, ставим системный
                self.session_combo.setCurrentIndex(0)  # Индекс системного сеанса
        else:  # Если текущего сеанса больше нет (редко, но возможно)
            self.current_session_key = self.NO_SESSION_KEY
            self.session_combo.setCurrentIndex(0)  # Ставим системный

        self.session_combo.blockSignals(False)  # Разблокируем сигнал

    def closeEvent(self, event):
        """Перехватываем закрытие окна логгера."""
        self.auto_save_timer.stop()
        if self.save_log():
            print(f"Log saved successfully on close to {self.log_file}")
        else:
            print(f"Failed to save log on close to {self.log_file}")
        super().closeEvent(event)


def open_connection(cfg):
    mb = ModbusClientSingleton()
    mb.configure(**cfg)
    return mb.connect()

def close_connection():
    ModbusClientSingleton().disconnect()

def read_registers(address, count=1, device_id=None):
    mb = ModbusClientSingleton()
    # при отсутствии явного device_id используем текущую конфигурацию
    cfg = mb.get_config()
    if device_id is None:
        device_id = cfg.get('device_id', 5) if cfg else 5
    # читаем через синглтон
    if not mb.is_connected():
        return None
    regs = mb.read_holding_registers(address, count=1, device_id=device_id)
    return regs  # список регистров или None

def get_db_connection():
    try:
        return psycopg2.connect(
            user='postgres', password='postgres',
            host='localhost', port='5432', database='mydb'
        )
    except Exception as e:
        print(f"Ошибка подключения: {e}")
        return None

def init_db():
    conn = get_db_connection()
    try:
        with conn:
            cursor = conn.cursor()
            # Обновленная структура таблицы с новыми столбцами
            cursor.execute("""
            CREATE TABLE IF NOT EXISTS sessions (
                session_id VARCHAR PRIMARY KEY,
                start_time TIMESTAMP,
                end_time TIMESTAMP,
                file_path TEXT,
                file_content JSONB,
                customer_name TEXT,
                tz_text TEXT,
                active BOOLEAN DEFAULT TRUE
            )
            """)
            # Проверка и добавление столбца customer_name, если его нет
            cursor.execute("""
                SELECT column_name
                FROM information_schema.columns
                WHERE table_name='sessions' AND column_name='customer_name';
            """)
            if cursor.fetchone() is None:
                cursor.execute("ALTER TABLE sessions ADD COLUMN customer_name TEXT;")

            # Проверка и добавление столбца tz_text, если его нет
            cursor.execute("""
                SELECT column_name
                FROM information_schema.columns
                WHERE table_name='sessions' AND column_name='tz_text';
            """)
            if cursor.fetchone() is None:
                cursor.execute("ALTER TABLE sessions ADD COLUMN tz_text TEXT;")

            cursor.close()
    finally:
        conn.close()

def create_session(duration_minutes=300, customer_name=None, tz_text=None, profile_id=None):
    session_id = str(uuid.uuid4())
    start_time = datetime.now()
    end_time = start_time + timedelta(minutes=duration_minutes)
    filename = f"{session_id}.json"
    file_path = os.path.join(BASE_PATH, filename)

    conn = get_db_connection()
    try:
        with conn:
            cursor = conn.cursor()
            cursor.execute(
                """
                INSERT INTO sessions (
                    session_id, start_time, end_time, file_path, active,
                    customer_name, tz_text
                ) VALUES (%s, %s, %s, %s, %s, %s, %s)
                """,
                (session_id, start_time, end_time, file_path, True, customer_name, tz_text)
            )
            cursor.close()
    finally:
        conn.close()

    with open(file_path, 'w', encoding='utf-8') as f:
        json.dump([], f)

    return session_id, file_path

def get_session_data(session_id, file_path):
    if not os.path.exists(file_path):
        print(f"Файл не найден: {file_path}")
        return [], [], [], [], []

    try:
        with open(file_path, 'r', encoding='utf-8') as f:
            data = json.load(f)
    except json.JSONDecodeError as e:
        print(f"Ошибка при чтении файла: {e}")
        return [], [], [], [], []

    # Фильтрация данных по session_id
    session_data = [entry for entry in data if entry.get('session_id') == session_id]

    times = []
    values1 = []
    values2 = []
    values3 = []
    values4 = []

    for entry in session_data:
        # Преобразуем время из строки в timestamp
        time_str = entry.get('time')
        try:
            dt = datetime.fromisoformat(time_str)
            timestamp = dt.timestamp()
        except ValueError:
            # В случае неправильного формата
            print(f"Некорректный формат времени: {time_str}")
            continue

        # Взяты значения из списка value
        value_list = entry.get('value', [0, 0, 0, 0])
        if len(value_list) >= 3:
            val1 = value_list[0]
            val2 = value_list[1]
            val3 = value_list[2]
            val4 = value_list[3]
        else:
            val1 = 0
            val2 = 0
            val3 = 0
            val4 = 0

        times.append(timestamp)
        values1.append(val1)
        values2.append(val2)
        values3.append(val3)
        values4.append(val4)

    return times, values1, values2, values3, values4

def stop_session(session_id):
    conn = get_db_connection()
    try:
        with conn:
            cursor = conn.cursor()
            cursor.execute("UPDATE sessions SET active=FALSE WHERE session_id=%s", (session_id,))
            cursor.close()
    finally:
        conn.close()

def start_session(session_id):
    conn = get_db_connection()
    try:
        with conn:
            cursor = conn.cursor()
            cursor.execute("UPDATE sessions SET active=TRUE WHERE session_id=%s", (session_id,))
            cursor.close()
    finally:
        conn.close()

def get_all_sessions():
    conn = get_db_connection()
    sessions = []
    try:
        with conn:
            cursor = conn.cursor()
            cursor.execute("""
                SELECT session_id, start_time, end_time, active, customer_name, tz_text
                FROM sessions
                ORDER BY start_time DESC
            """)
            rows = cursor.fetchall()
            for row in rows:
                sessions.append({
                    'session_id': row[0],
                    'start_time': row[1],
                    'end_time': row[2],
                    'active': row[3],
                    'customer_name': row[4],
                    'tz_text': row[5]
                })
            cursor.close()
    finally:
        conn.close()
    return sessions

def get_active_session():
    conn = get_db_connection()
    session = None
    try:
        with conn:
            cursor = conn.cursor()
            now = datetime.now()
            cursor.execute("""
                SELECT session_id, start_time, end_time, file_path, customer_name, tz_text
                FROM sessions
                WHERE active=TRUE AND end_time > %s
                ORDER BY start_time DESC
                LIMIT 1
            """, (now,))
            row = cursor.fetchone()
            if row:
                session = {
                    'session_id': row[0],
                    'start_time': row[1],
                    'end_time': row[2],
                    'file_path': row[3],
                    'customer_name': row[4],
                    'tz_text': row[5]
                }
            cursor.close()
    finally:
        conn.close()
    return session

# def append_data(session):
#     file_path = session['file_path']
#     print('пошла функция append_data')
#     try:
#         with open(file_path, 'r', encoding='utf-8') as f:
#             data = json.load(f)
#     except (FileNotFoundError, json.JSONDecodeError):
#         data = []
#
#     # Обеспечиваем соединение
#     if not self.mb.is_connected():
#         mb.configure(**current_modbus_config)
#         mb.connect()
#     if not self.mb.is_connected():
#         data.append({
#             "time": datetime.now().isoformat(),
#             "value": [0, 0, 0],
#             "session_id": session['session_id']
#         })
#         with open(file_path, 'w', encoding='utf-8') as f:
#             json.dump(data, f, ensure_ascii=False, indent=4)
#         return
#
#     device_id = current_modbus_config.get('device_id', 5)
#
#     # Чтение через позиционные аргументы (чтобы совместить с вашей версией PyModbus)
#     reg1 = mb.read_holding_registers(5207, 1, device_id)
#     value1 = reg1[0] if reg1 else 0
#
#     reg2 = mb.read_holding_registers(5209, 1, device_id)
#     value2 = reg2[0] if reg2 else 0
#
#     reg3 = mb.read_holding_registers(5208, 1, device_id)
#     value3 = reg3[0] if reg3 else 0
#
#     data.append({
#         "time": datetime.now().isoformat(),
#         "value": [value1, value2, value3],
#         "session_id": session['session_id']
#     })
#
#     with open(file_path, 'w', encoding='utf-8') as f:
#         json.dump(data, f, ensure_ascii=False, indent=4)

def data_generator(stop_event, update_ui_callback, main_window):
    while not stop_event.is_set():
        session = get_active_session()
        if session:
            print('Всё ок')
            main_window.append_data(session)
            update_ui_callback()
        time.sleep(1)
    if hasattr(main_window, 'data_update'):
        main_window.data_update.emit()
        time.sleep(1)
    if hasattr(main_window, 'data_generation_stopped'):
        main_window.data_generation_stopped.emit()


def load_session_file_content(session_id: str):
    """
    Читает файл по path из sessions.file_path и сохраняет его содержимое в sessions.file_content (JSONB).
    Если файл содержит валидный JSON, сохраняем как JSONB.
    Если файл не является валидным JSON, сохраняем как TEXT (строку).
    """
    conn = get_db_connection()
    try:
        with conn:
            with conn.cursor() as cur:
                # Получаем путь к файлу для сессии
                cur.execute("SELECT file_path FROM sessions WHERE session_id = %s;", (session_id,))
                row = cur.fetchone()
                if not row or not row[0]:
                    return False  # Нет файла
                path = row[0]

                if not os.path.exists(path):
                    return False  # Файл не найден

                try:
                    with open(path, 'r', encoding='utf-8') as f:
                        content = json.load(f)
                    # Сохраняем как JSONB
                    cur.execute(
                        "UPDATE sessions SET file_content = %s WHERE session_id = %s;",
                        (extras.Json(content), session_id)
                    )
                except json.JSONDecodeError:
                    # Файл не JSON, читаем как текст
                    with open(path, 'r', encoding='utf-8') as f:
                        text = f.read()
                    # Сохраняем как TEXT (конвертируем в строку)
                    cur.execute(
                        "UPDATE sessions SET file_content = %s WHERE session_id = %s;",
                        (text, session_id)
                    )
                return True
    finally:
        conn.close()

def update_all_sessions_file_content():
    """
    Обновляет file_content для всех сессий в таблице.
    """
    conn = get_db_connection()
    try:
        with conn:
            with conn.cursor() as cur:
                cur.execute("SELECT session_id FROM sessions;")
                ids = [row[0] for row in cur.fetchall()]

        # Обновляем контент по каждому session_id (вне транзакции последовательно)
        for sid in ids:
            load_session_file_content(sid)

    finally:
        conn.close()

class SessionManagerController:
    closed = pyqtSignal()

    def __init__(self):
        self.app = None

    def get_app(self):
        return self.app

    def set_app(self, app):
        self.app = app

    def show_app(self):
        if self.app is None:
            self.app = SessionManagerApp()
            self.app.closed.connect(self.clear_app)
        if not self.app.isVisible():
            self.app.show()
        self.app.raise_()
        self.app.activateWindow()
        return self.app

    def clear_app(self):
        # Очистить ссылку на приложение, чтобы последующий запрос вновь создавал окно
        self.app = None

    def start_session(self):
        app = self.show_app()
        if hasattr(app, 'start_session'):
            app.start_session()

    def stop_session(self):
        if self.app:
            if hasattr(self.app, 'stop_selected_session'):
                self.app.stop_selected_session()
            if hasattr(self.app, 'stop_data_generation'):
                self.app.stop_data_generation()
        try:
            self.app.close()
        except Exception:
            print('Не получилось, но мы попробовали!')  # self.app = None #

    def closeEvent(self, event):
        self.closed.emit()
        super().closeEvent(event)


class ButtonManager(QMainWindow):
    closed = pyqtSignal()

    def __init__(self, parent=None, log_window=None):
        super().__init__(parent)
        self.app = None
        self.is_running = False
        self.thread = None
        self.mb = ModbusClientSingleton()
        self.log_window = log_window


        self.setWindowTitle("Кнопки управления регулятором")
        self.setFixedSize(550, 250)

        self._setup_ui()

    def _setup_ui(self):
        # Центральный виджет и сеточная раскладка
        central_widget = QWidget()
        self.setCentralWidget(central_widget)

        grid = QGridLayout()
        central_widget.setLayout(grid)

        # Создаём 6 кнопок через методы button_of_one/..../button_of_six
        btn1 = self.button_of_one()
        btn2 = self.button_of_two()
        btn3 = self.button_of_three()
        btn4 = self.button_of_four()
        btn5 = self.button_of_five()
        btn6 = self.button_of_six()

        # Расположим кнопки в сетке 2x3
        grid.addWidget(btn1, 0, 0)
        grid.addWidget(btn2, 0, 1)
        grid.addWidget(btn3, 0, 2)
        grid.addWidget(btn4, 1, 0)
        grid.addWidget(btn5, 1, 1)
        grid.addWidget(btn6, 1, 2)

        # Равномерное заполнение площади
        for r in range(2):
            grid.setRowStretch(r, 1)
        for c in range(3):
            grid.setColumnStretch(c, 1)

    def button_of_one(self):
        btn = QPushButton("Кнопка1")
        btn.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)
        btn.clicked.connect(lambda checked, idx=1: self.button_clicked(idx))
        return btn

    def button_of_two(self):
        btn = QPushButton("Кнопка2")
        btn.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)
        btn.clicked.connect(lambda checked, idx=2: self.button_clicked(idx))
        return btn

    def button_of_three(self):
        btn = QPushButton("Кнопка3")
        btn.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)
        btn.clicked.connect(lambda checked, idx=3: self.button_clicked(idx))
        return btn

    def button_of_four(self):
        btn = QPushButton("Кнопка4")
        btn.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)
        btn.clicked.connect(lambda checked, idx=4: self.button_clicked(idx))
        return btn

    def button_of_five(self):
        btn = QPushButton("Кнопка5")
        btn.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)
        btn.clicked.connect(lambda checked, idx=5: self.button_clicked(idx))
        return btn

    def button_of_six(self):
        btn = QPushButton("Кнопка6")
        btn.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)
        btn.clicked.connect(lambda checked, idx=6: self.button_clicked(idx))
        return btn

    def button_clicked(self, idx):
        print(f"Была нажата {idx} кнопка. Нажатие успешно")


    def closeEvent(self, event):
        self.closed.emit()
        super().closeEvent(event)

# -------------------- Новые утилиты для общего файла --------------------

COMMON_FILE_PATH = os.path.join(BASE_PATH, 'common.json')
_COMMON_WRITE_LOCK = threading.Lock()

def ensure_common_file():
    """Гарантирует существование общего JSON-файла и директории BASE_PATH."""
    os.makedirs(BASE_PATH, exist_ok=True)
    if not os.path.exists(COMMON_FILE_PATH):
        with open(COMMON_FILE_PATH, 'w', encoding='utf-8') as f:
            json.dump([], f, ensure_ascii=False, indent=4)

def clear_common_file():
    """Полностью очищает общий JSON-файл."""
    with _COMMON_WRITE_LOCK:
        ensure_common_file()
        with open(COMMON_FILE_PATH, 'w', encoding='utf-8') as f:
            json.dump([], f, ensure_ascii=False, indent=4)

def copy_entries_to_common(stop_event):
    """
    Постоянно копирует новые записи из активной сессии в общий JSON в реальном времени.
    Работает только для одной активной сессии (get_active_session).
    """
    ensure_common_file()
    last_index = 0

    while not stop_event.is_set():
        session = get_active_session()
        if session and session.get('file_path'):
            src_path = session['file_path']
            try:
                with open(src_path, 'r', encoding='utf-8') as f:
                    data = json.load(f)
            except (FileNotFoundError, json.JSONDecodeError):
                data = []

            if len(data) > last_index:
                new_entries = data[last_index:]
                with _COMMON_WRITE_LOCK:
                    # Загружаем текущий общий файл
                    try:
                        with open(COMMON_FILE_PATH, 'r', encoding='utf-8') as cf:
                            common = json.load(cf)
                    except (FileNotFoundError, json.JSONDecodeError):
                        common = []
                    # Добавляем новые записи
                    common.extend(new_entries)
                    with open(COMMON_FILE_PATH, 'w', encoding='utf-8') as cf:
                        json.dump(common, cf, ensure_ascii=False, indent=4)

                last_index = len(data)

        time.sleep(0.2)  # небольшая задержка для минимальной нагрузки

# -------------------- Интеграция в вашу текущую логику --------------------


class SessionManagerApp(QMainWindow):
    closed = pyqtSignal()
    content_updated = pyqtSignal()
    data_generation_stopped = pyqtSignal()

    def __init__(self, parent=None):
        super().__init__(parent)
        self.content_updated.connect(self.refresh_sessions)
        self.is_running = False
        self.thread = None
        self.setWindowTitle("Настройка сессий ООО НПП АГРЕГАТ")
        self.setFixedSize(1500, 650)
        self.sessions = []
        self.mb = ModbusClientSingleton()
        self.current_modbus_config = self.mb.get_config()
        self._session_active = False
        self.data_timer = None

        self.registers_config_raw = self._load_registers()  # Загружаем исходный JSON как есть
        # Преобразуем для удобства, сохраняя ключ (индекс)
        self.registers_config = {key: data for key, data in self.registers_config_raw.items()}

        self.active_profile = self._load_profile_from_path(ACTIVE_PROFILE_PATH)
        if isinstance(self.active_profile, dict) and self.active_profile:
            self.current_profile = self.active_profile
        else:
            self.current_profile = self._load_profile_from_path(COMMON_FILE_PATH2)
        # Инициализация элементов интерфейса
        self.create_widgets()

        # Установка путей и переменных для мониторинга файла
        self.json_file_path = ''  # задайте путь к вашему JSON файлу
        self.last_read_index = 0
        self.sessions_id = 0

        self.data_generation_stopped.connect(self.on_data_generation_stopped)
        # Запуск фонового потока данных (пример)
        self.stop_event = threading.Event()
        self.data_thread = threading.Thread(target=data_generator, args=(self.stop_event, self.refresh_sessions, self),
                                            daemon=True)
        self.data_thread.start()

        # Мониторинг файла

        # Запуск периодического обновления списков с помощью QTimer
        self.refresh_timer = QTimer(self)
        self.refresh_timer.timeout.connect(self.refresh_sessions)
        self.refresh_timer.start(5000)  # каждые 5000 мс

        # Вызов первой проверки и обновления
        self.refresh_sessions()

        # self.start_monitoring()
        self.show()

        self._content_updater_stop = threading.Event()
        self._content_updater_thread = threading.Thread(
            target=self._active_session_content_updater, daemon=True
        )
        self._content_updater_thread.start()

        # Запуск мониторинга новых записей

        # ---------------- Новые элементы: копирование в общий файл ----------------
        # Замечание: копирование осуществляется в отдельном потоке и относится к одному активному файлу сессии
        self._copy_stop_event = threading.Event()
        self._copy_thread = threading.Thread(target=copy_entries_to_common, args=(self._copy_stop_event,), daemon=True)
        self._copy_thread.start()
    # ---------------- UI элементы ----------------

    def _load_registers(self):
        """Загружает конфигурацию регистров из JSON и возвращает как словарь."""
        try:
            with open(REGISTERS_FILE, 'r', encoding='utf-8') as f:
                registers_data = json.load(f)
                print(f"Конфигурация регистров успешно загружена из {REGISTERS_FILE}")
                # Важно: здесь мы возвращаем сырой словарь, чтобы сохранить ключи ("0", "1"...)
                return registers_data
        except FileNotFoundError:
            print(f"ОШИБКА: Файл с регистрами не найден по пути {REGISTERS_FILE}. Используется пустая конфигурация.")
            return {} # Возвращаем пустой словарь, если файл не найден
        except json.JSONDecodeError as e:
            print(f"ОШИБКА: Не удалось прочитать JSON из {REGISTERS_FILE}. {e}. Используется пустая конфигурация.")
            return {} # Возвращаем пустой словарь при ошибке парсинга

    # ----------------------------------------------------

    def on_data_generation_stopped(self):
        # Отключаем Modbus через основной поток (UI-safe)
        try:
            if self.mb and self.mb.is_connected():
                self.mb.disconnect()
                print("Modbus disconnected after data generation stopped.")
        except Exception as e:
            print(f"Error during Modbus disconnect: {e}")

    def stop_data_generation(self):
        # Остановить генератор данных
        if hasattr(self, 'stop_event') and not self.stop_event.is_set():
            self.stop_event.set()
        if hasattr(self, 'data_thread') and self.data_thread.is_alive():
            self.data_thread.join(timeout=3)
        # Сообщаем об остановке для безопасного отключения Modbus
        self.data_generation_stopped.emit()

    def append_data(self, session):
        file_path = session['file_path']
        print('Пошла функция append_data')

        try:
            with open(file_path, 'r', encoding='utf-8') as f:
                data = json.load(f)
        except (FileNotFoundError, json.JSONDecodeError):
            data = []

        # Передаем конфигурацию в mb.configure только если mb еще не подключен
        # Если mb уже подключен (например, через ModbusManagerWidget), то он будет использовать текущую
        # Это позволяет динамически менять конфигурацию ModbusManagerWidget.
        if not self.mb.is_connected():
            self.mb.configure(**self.current_modbus_config)  # Используем загруженную конфиг
            self.mb.connect()

        # Если Modbus не подключен, записываем нули для каждого настроенного регистра
        if not self.mb.is_connected():
            num_registers = sum(1 for _ in self.registers_config)  # Правильнее получить количество
            data.append({
                "time": datetime.now().isoformat(),
                "value": [0] * num_registers,  # Создаем список нулей нужной длины
                "session_id": session['session_id']
            })
            # ... (запись в файл) ...
            with open(file_path, 'w', encoding='utf-8') as f:
                json.dump(data, f, ensure_ascii=False, indent=4)
            print("Modbus not connected, wrote zeros.")
            return  # Добавил return, чтобы не продолжать, если не подключились

        # device_id теперь берем из текущей конфигурации синглтона.
        # Важно: self.current_modbus_config всегда содержит последнюю известную конфигурацию.
        device_id = self.mb.get_config().get('device_id', DEFAULT_DEVICE_ID)  # Берем из актуальной конфиг. синглтона
        # Или, если self.current_modbus_config всегда актуален
        # device_id = self.current_modbus_config.get('device_id', DEFAULT_DEVICE_ID)

        read_values = []  # Список для сырых значений
        # processed_values = {}  # Словарь для обработанных значений (если нужны) - не используется в append_data, можно убрать

        # Сортируем ключи, чтобы порядок всегда был одинаковым
        sorted_keys = sorted(self.registers_config.keys(), key=int)

        for slot_index_str in sorted_keys:
            register_info = self.registers_config[slot_index_str]

            try:
                address = int(register_info['address'])
                # Здесь device_id больше не передается в read_holding_registers,
                # Он обрабатывается фреймером ModbusClientSingleton
                result_registers = self.mb.read_holding_registers(address, 1, device_id=5)  # Только address и count
                raw_value = result_registers[
                    0] if result_registers else 0  # Результат - это список, берем первое значение

                # Сохраняем сырое значение
                read_values.append(raw_value)

                # --- Применение коэффициентов и вычисление final_value ---
                final_value = raw_value  # По умолчанию, final_value = сырому значению (для случаев без специфических коэффициентов)

                if 'coeffs' in register_info:
                    coeffs = register_info['coeffs']
                    # Получаем значения коэффициентов, используя '0' как значение по умолчанию.
                    # Важно: приводим к float сразу при чтении.
                    general_coeff = float(coeffs.get('general_coeff', '0') or '0')
                    sensor_coeff = float(coeffs.get('sensor_coeff', '0') or '0')
                    negative_coeff = float(coeffs.get('negative_coeff', '0') or '0')

                    # Блок обработки для регистра '0' (и других, если есть)
                    # Используем elif для каждого уникального `slot_index_str`
                    if slot_index_str == '0':
                        D1 = raw_value
                        D2 = D1 - general_coeff
                        regD542_val = sensor_coeff
                        D3 = regD542_val * 10000
                        # Проверка на ноль перед делением
                        D4 = D3 / (
                            negative_coeff if negative_coeff != 0 else 3200)  # используем 3200 как дефолт, если negative_coeff = 0
                        D5 = D2 * D4
                        D6 = D5 / 10000
                        division_val = 10.0
                        if division_val == 0: division_val = 1  # Избегаем деления на ноль

                        rounded_D6 = D6  # Округляем до целого

                        final_value = round(rounded_D6 / division_val + 0.2, 3)

                    elif slot_index_str == '1':  # Второй регистр (Normal 2)

                        D1 = raw_value
                        D2 = D1 - general_coeff
                        regD538_val = sensor_coeff
                        D3 = regD538_val * 10000
                        D4 = D3 / (negative_coeff if negative_coeff != 0 else 800)
                        D5 = D2 * D4
                        D6 = D5 / 10000
                        division_val = 10.0
                        if division_val == 0: division_val = 1
                        final_value = round(D6 / division_val + 0.2, 3)

                    elif slot_index_str == '2':  # Третий регистр (Normal 3)

                        D1 = raw_value
                        D2 = D1 - general_coeff
                        regD540_val = sensor_coeff
                        D3 = regD540_val * 10000
                        D4 = D3 / (negative_coeff if negative_coeff != 0 else 800)
                        D5 = D2 * D4
                        D6 = D5 / 10000
                        division_val = 10.0
                        if division_val == 0: division_val = 1
                        final_value = round(D6 / division_val + 0.2, 3)

                    elif slot_index_str == '3':  # Четвертый регистр (Normal 4)

                        D1 = raw_value
                        D2 = D1 - general_coeff
                        regD542_val = sensor_coeff
                        D3 = regD542_val * 10000
                        D4 = D3 / (negative_coeff if negative_coeff != 0 else 3200)
                        D5 = D2 * D4
                        D6 = D5 / 10000
                        division_val = 10.0
                        if division_val == 0: division_val = 1
                        final_value = round(D6 / division_val + 0.2, 3)

                    else:
                        final_value = 0

                read_values[-1] = final_value  # Перезаписываем последнее добавленное значение на final_value

            except (KeyError, ValueError, TypeError, IndexError) as e:  # Добавил IndexError для result_registers[0]
                print(
                    f"Ошибка при обработке регистра '{register_info.get('name', slot_index_str)}' (адрес: {register_info.get('address', 'N/A')}): {e}. Записано значение 0.")
                # Если произошла ошибка, и `read_values` уже содержит `raw_value`,
                # то просто заменяем его на 0. Если еще не содержит, то добавляем 0.
                if len(read_values) > int(slot_index_str):
                    read_values[int(slot_index_str)] = 0
                else:
                    read_values.append(0)

        # Записываем в файл массив всех обработанных значений (или сырых, если не было обработки)
        data.append({
            "time": datetime.now().isoformat(),
            "value": read_values,
            "session_id": session['session_id']
        })

        with open(file_path, 'w', encoding='utf-8') as f:
            json.dump(data, f, ensure_ascii=False, indent=4)
        print(f"Data appended to {file_path}")

    def create_widgets(self):
        # Центральный виджет и основной лэйаут
        central_widget = QWidget()
        layout = QVBoxLayout()

        # Кнопка "Начать сессию"
        self.btn_start = QPushButton("Начать сессию")
        self.btn_start.clicked.connect(self.start_session)
        layout.addWidget(self.btn_start, alignment=Qt.AlignTop)

        # Таблица сессий
        self.sessions_list = QTableWidget()
        self.sessions_list.setColumnCount(6)
        self.sessions_list.setHorizontalHeaderLabels(['ID', 'Время начала', 'Время окончания', 'Статус', 'Имя заказчика', 'Номер ТЗ'])
        self.sessions_list.setSelectionBehavior(QTableWidget.SelectRows)
        self.sessions_list.setSelectionMode(QTableWidget.SingleSelection)
        self.sessions_list.horizontalHeader().setStretchLastSection(True)
        layout.addWidget(self.sessions_list)

        # Кнопка "Остановить выбранную"
        self.btn_stop = QPushButton("Остановить выбранную")
        self.btn_stop.clicked.connect(self.stop_selected_session)
        layout.addWidget(self.btn_stop, alignment=Qt.AlignTop)

        # Кнопка очистки общего JSON
        self.btn_clear_common = QPushButton("Очистить общий JSON")
        self.btn_clear_common.clicked.connect(self.clear_common_file_action)
        layout.addWidget(self.btn_clear_common, alignment=Qt.AlignTop)

        central_widget.setLayout(layout)
        self.setCentralWidget(central_widget)

    # ---------------- Дополнительные методы ----------------
    def start_periodic_refresh(self):
        self.timer = QTimer()
        self.timer.timeout.connect(self.refresh_sessions)
        self.timer.start(5000)  # каждые 5000 мс

    def _load_profile_from_path(self, path):
        try:
            with open(path, 'r', encoding='utf-8') as f:
                data = json.load(f)
        except (FileNotFoundError, json.JSONDecodeError):
            return {}
        profile = {}
        if isinstance(data, dict):
            profile = data
        elif isinstance(data, list) and len(data) > 0 and isinstance(data[0], dict):
            profile = data[0]
        else:
            profile = {}

        # Нормализация ключей под ваши ожидания
        if "Имя Заказчика" not in profile:
            profile["Имя Заказчика"] = profile.get("customer_name", "")
        if "Номер ТЗ" not in profile:
            profile["Номер ТЗ"] = profile.get("tz_text", "")

        return profile

    def _sessions_changed(self, old, new):
        if old is None:
            return True
        if len(old) != len(new):
            return True
        for a, b in zip(old, new):
            if (a.get('session_id') != b.get('session_id') or a.get('start_time') != b.get('start_time') or
                    a.get('end_time') != b.get('end_time') or a.get('active') != b.get('active')):
                return True
        return False

    def refresh_sessions(self):
        new_sessions = get_all_sessions()
        if not self._sessions_changed(self.sessions, new_sessions):
            return

        self.sessions = new_sessions
        self.sessions_list.blockSignals(True)
        self.sessions_list.setUpdatesEnabled(False)
        self.sessions_list.setRowCount(0)

        for session in self.sessions:
            start = session['start_time'].strftime('%Y-%m-%d %H:%M:%S')
            end = session['end_time'].strftime('%Y-%m-%d %H:%M:%S')
            status = 'Активна' if session['active'] else 'Завершена'
            customer = session.get('customer_name') or ''
            tz = session.get('tz_text') or ''

            row_position = self.sessions_list.rowCount()
            self.sessions_list.insertRow(row_position)
            self.sessions_list.setItem(row_position, 0, QTableWidgetItem(str(session['session_id'])))
            self.sessions_list.setItem(row_position, 1, QTableWidgetItem(start))
            self.sessions_list.setItem(row_position, 2, QTableWidgetItem(end))
            self.sessions_list.setItem(row_position, 3, QTableWidgetItem(status))
            self.sessions_list.setItem(row_position, 4, QTableWidgetItem(customer))
            self.sessions_list.setItem(row_position, 5, QTableWidgetItem(tz))


        # Восстановление выбора (если было)
        selected_rows = self.sessions_list.selectionModel().selectedRows()
        if selected_rows:
            for index in selected_rows:
                self.sessions_list.selectRow(index.row())
        elif self.sessions_list.rowCount() > 0:
            self.sessions_list.selectRow(0)

        # Возвращаем доступность обновления
        self.sessions_list.blockSignals(False)
        self.sessions_list.setUpdatesEnabled(True)

    def start_session(self):
        profile = self.current_profile or {}
        if not isinstance(profile, dict): profile = {}
        customer_name = profile.get("Имя Заказчика") or profile.get("customer_name") or ""
        tz_text = profile.get("Номер ТЗ") or profile.get("tz_text") or ""

        session_id, file_path = create_session(customer_name=customer_name, tz_text=tz_text)
        self.json_file_path = file_path
        self.sessions_id = session_id
        QMessageBox.information(self, "Создана сессия", "Новая сессия создана.")
        self.refresh_sessions()

    def data_all_bd(self):
        return self.json_file_path, self.sessions_id

    def stop_selected_session(self):
        selected_rows = self.sessions_list.selectionModel().selectedRows()
        if not selected_rows:
            QMessageBox.warning(self, "Не выбрана", "Выберите сессию для остановки.")
            return
        row = selected_rows[0].row()
        session_id_item = self.sessions_list.item(row, 0)
        session_id = session_id_item.text()
        # Поиск и остановка сессии
        for session in self.sessions:
            if session['session_id'] == session_id:
                if not session['active']:
                    QMessageBox.information(self, "Готово", "Эта сессия уже завершена.")
                else:
                    stop_session(session_id)
                    QMessageBox.information(self, "Остановка", f"Сессия {session_id} остановлена.")
                break
        self.refresh_sessions()


    def _get_active_session_file(self):
        """Возвращает (session_id, file_path) активной сессии из БД."""
        try:
            conn = get_db_connection()
            with conn:
                with conn.cursor() as cur:
                    cur.execute("""
                        SELECT session_id, file_path
                        FROM sessions
                        WHERE active = TRUE
                        ORDER BY start_time DESC
                        LIMIT 1;
                    """)
                    row = cur.fetchone()
                    if row:
                        return row[0], row[1]
        except Exception as e:
            print(f"Ошибка получения активной сессии: {e}")
        finally:
            try:
                conn.close()
            except Exception:
                pass
        return None, None

    def _read_file_content(self, path):
        """Читает файл и возвращает JSON-объект или текст в виде JSON-структуры."""
        if not path or not os.path.exists(path):
            return None
        try:
            with open(path, 'r', encoding='utf-8') as f:
                raw = f.read()
            try:
                return json.loads(raw)
            except json.JSONDecodeError:
                # не JSON: сохраняем как JSON-объект с текстом
                return {"text": raw}
        except Exception as e:
            print(f"Ошибка чтения файла {path}: {e}")
            return None

    def _store_session_content(self, session_id, content):
        """Сохраняет content в sessions.file_content (JSONB) и обновляет customer_name и tz_text из первого элемента списка."""
        if not session_id or content is None:
            return
        try:
            conn = get_db_connection()
            with conn:
                with conn.cursor() as cur:
                    customer_name = None
                    tz_text = None

                    # Проверяем, что content - список с элементами-словами
                    if isinstance(content, list) and len(content) > 0 and isinstance(content[0], dict):
                        first_entry = content[0]
                        customer_name = first_entry.get("Имя Заказчика")
                        tz_text = first_entry.get("Номер ТЗ")

                        if customer_name is not None or tz_text is not None:
                            cur.execute(
                                """
                                UPDATE sessions
                                SET customer_name = %s, tz_text = %s
                                WHERE session_id = %s;
                                """,
                                (customer_name, tz_text, session_id)
                            )

                    # Сохраняем в file_content как JSONB
                    cur.execute(
                        "UPDATE sessions SET file_content = %s WHERE session_id = %s;",
                        (extras.Json(content), session_id)
                    )
        except Exception as e:
            print(f"Ошибка сохранения содержимого файла для сессии {session_id}: {e}")
        finally:
            try:
                if conn:
                    conn.close()
            except Exception:
                pass

    def _active_session_content_updater(self, poll_interval=1.0):
        last_session_id = None
        last_path = None
        last_mtime = None
        last_size = None

        while not self._content_updater_stop.is_set():
            session_id, file_path = self._get_active_session_file()
            if session_id and file_path:
                try:
                    current_mtime = os.path.getmtime(file_path)
                    current_size = os.path.getsize(file_path)
                except OSError:
                    current_mtime = None
                    current_size = None

                if (session_id != last_session_id) or (file_path != last_path) or \
                        (last_mtime != current_mtime) or (last_size != current_size):
                    content = self._read_file_content(file_path)
                    if content is not None:
                        self._store_session_content(session_id, content)
                    self.content_updated.emit()
                    last_session_id = session_id
                    last_path = file_path
                    last_mtime = current_mtime
                    last_size = current_size

            time.sleep(poll_interval)

    def _stop_all_active_sessions(self):
        # Остановить все активные сессии в БД
        try:
            conn = get_db_connection()
            with conn:
                with conn.cursor() as cur:
                    cur.execute("SELECT session_id FROM sessions WHERE active = TRUE;")
                    rows = cur.fetchall()
                    for row in rows:
                        session_id = row[0]
                        try:
                            # Используем существующую глобальную функцию остановки сессии
                            stop_session(session_id)
                        except Exception as e:
                            print(f"Ошибка остановки сессии {session_id}: {e}")
        except Exception as e:
            print(f"Ошибка доступа к БД при остановке активных сессий: {e}")
        finally:
            try:
                conn.close()
            except Exception:
                pass

    def on_close(self):
        # Остановить существующие потоки
        #self.stop_monitoring()
        self.stop_event.set()
        self.stop_data_generation()
        # Остановить динамическое заполнение содержимого активной сессии
        if hasattr(self, '_content_updater_stop'):
            self._content_updater_stop.set()
        if hasattr(self, '_content_updater_thread') and self._content_updater_thread.is_alive():
            self._content_updater_thread.join(timeout=1)

        # Остановка копирования и закрытие окна
        self._copy_stop_event.set()
        if self._copy_thread.is_alive():
            self._copy_thread.join(timeout=1)
        self.close()

    # При необходимости переопределите closeEvent аналогично
    def closeEvent(self, event):
        self._stop_all_active_sessions()

        # Грейсфул-остановка фона (если у вас есть stop_event/фонтовый поток)
        try:
            if hasattr(self, 'stop_event') and not self.stop_event.is_set():
                self.stop_event.set()
            if hasattr(self, 'data_thread') and self.data_thread.is_alive():
                self.data_thread.join(timeout=2)
        except Exception as e:
            print(f"Ошибка при остановке фоновых потоков на закрытие: {e}")

        self.on_close()
        self.closed.emit()
        super().closeEvent(event)
        event.accept()

    # -----------------action для общего файла ----------------
    def clear_common_file_action(self):
        """Обработчик кнопки очистки общего файла."""
        clear_common_file()
        QMessageBox.information(self, "Готово", "Общий JSON очищен.")



def insert_random_value(value, value2):
    conn = get_db_connection()
    if conn:
        try:
            with conn:
                cursor = conn.cursor()
                cursor.execute(
                    "INSERT INTO data_points2 (time, value, value2) VALUES (%s, %s, %s)",
                    (datetime.now(), value, value2)
                )
                cursor.close()
                conn.commit()
        except Exception as e:
            print(f"Ошибка вставки данных: {e}")
        finally:
            conn.close()

def get_all_values():
    conn = get_db_connection()
    if conn:
        try:
            cursor = conn.cursor()
            cursor.execute("SELECT time, value, value2 FROM data_points2 ORDER BY time")
            data = cursor.fetchall()
            cursor.close()
            return data
        except Exception as e:
            print(f"Ошибка получения данных: {e}")

            return []
        finally:
            conn.close()
    return []


class HelpPageBase(QWidget):
    """ Базовый класс для страниц справки """
    back_requested = pyqtSignal() # Сигнал для возврата на главную страницу справки

    def __init__(self, parent_window, title="Страница справки", content=""):
        super().__init__(parent_window)
        self.parent_window = parent_window # Ссылка на HelpWindow
        self.title = title
        self.content = content

        layout = QVBoxLayout(self)

        # Заголовок страницы
        title_label = QLabel(self.title)
        title_label.setFont(QFont("Arial", 16, QFont.Bold))
        title_label.setAlignment(Qt.AlignCenter)
        layout.addWidget(title_label)

        # Область для основного текста, с возможностью прокрутки
        self.scroll_area = QScrollArea(self)
        self.scroll_area.setWidgetResizable(True)
        content_widget = QWidget()
        content_layout = QVBoxLayout(content_widget)

        # Текст справки. Используем HTML для имитации гиперссылок.
        # Здесь будет содержаться текст с <a href="...">...</a>
        self.text_label = QLabel()
        self.text_label.setWordWrap(True)
        self.text_label.setAlignment(Qt.AlignTop | Qt.AlignLeft)
        self.text_label.setFont(QFont("Arial", 11))
        content_layout.addWidget(self.text_label) # Добавляем QLabel в layout виджета для прокрутки

        self.scroll_area.setWidget(content_widget) # Устанавливаем виджет с контентом в QScrollArea
        layout.addWidget(self.scroll_area)

        # Кнопка "Назад"
        back_button = QPushButton("Назад")
        back_button.clicked.connect(self.back_requested.emit)
        layout.addWidget(back_button)

        self.update_content(self.content) # Устанавливаем начальный контент

    def update_content(self, html_content):
        """ Обновляет HTML контент метки """
        self.text_label.setText(html_content)
        # Важно: Для обработки кликов по <a> тегам в QLabel, нужно настроить HTML
        # и, возможно, использовать setOpenExternalLinks(True) или переопределить mousePressEvent
        # Здесь мы сделаем простую имитацию, где клик по ссылке (по тегу <a>)
        # будет вызывать метод родителя для переключения на другую страницу.
        # Для этого понадобится обработчик в HelpWindow.

    def set_html_content_with_links(self, html_content):
        """ Устанавливает HTML контент и подключает обработку ссылок """
        self.text_label.setText(html_content)
        self.text_label.setOpenExternalLinks(True) # Позволяет открывать ссылки внешне, для внутренних ссылок нужно другое решение


# --- Реализация конкретных страниц справки ---

class HelpPage1(HelpPageBase):
    def __init__(self, parent_window):
        content = """
        <h1>Раздел 1: Обзор программы</h1>
        <p>Добро пожаловать в раздел 1!</p>
        <p>Здесь вы найдете основную информацию о функционале программы.</p>
        <p><b>Ключевые возможности:</b></p>
        <ul>
            <li>Анализ данных</li>
            <li>Визуализация</li>
            <li>Работа с Modbus</li>
        </ul>
        <p>Для более подробной информации перейдите к другим разделам:</p>
        <p><a href="page2">Раздел 2: Настройка Modbus</a></p>
        <p><a href="page3">Раздел 3: Работа с данными</a></p>
        <p><a href="page4">Раздел 4: Графики</a></p>
        <p><a href="page5">Раздел 5: Журнал событий</a></p>
        <p><a href="page6">Раздел 6: Экспорт данных</a></p>
        """
        super().__init__(parent_window, title="Раздел 1: Обзор", content=content)

class HelpPage2(HelpPageBase):
    def __init__(self, parent_window):
        content = """
        <h1>Раздел 2: Настройка Modbus</h1>
        <p>Этот раздел посвящен настройке соединения Modbus.</p>
        <p>Здесь вы можете указать параметры порта, скорость, четность и другие настройки.</p>
        <p><b>Параметры:</b></p>
        <ul>
            <li>COM-порт</li>
            <li>Скорость (Baud Rate)</li>
            <li>Четность (Parity)</li>
            <li>Биты данных (Data Bits)</li>
            <li>Стоповые биты (Stop Bits)</li>
        </ul>
        <p>Для возврата к списку:</p>
        <p><a href="back">Назад к меню</a></p>
        <p>Другие разделы:</p>
        <p><a href="page1">Раздел 1: Обзор</a></p>
        <p><a href="page3">Раздел 3: Работа с данными</a></p>
        <p><a href="page4">Раздел 4: Графики</a></p>
        <p><a href="page5">Раздел 5: Журнал событий</a></p>
        <p><a href="page6">Раздел 6: Экспорт данных</a></p>
        """
        super().__init__(parent_window, title="Раздел 2: Настройка Modbus", content=content)

class HelpPage3(HelpPageBase):
    def __init__(self, parent_window):
        content = """
        <h1>Раздел 3: Работа с данными</h1>
        <p>Здесь описана работа с данными: импорт, экспорт, очистка.</p>
        <p><b>Основные операции:</b></p>
        <ul>
            <li>Импорт из Excel</li>
            <li>Экспорт в Excel</li>
            <li>Экспорт графиков в Word</li>
            <li>Очистка данных графиков</li>
            <li>Управление сессиями</li>
        </ul>
        <p>Больше информации:</p>
        <p><a href="page1">Раздел 1: Обзор</a></p>
        <p><a href="page2">Раздел 2: Настройка Modbus</a></p>
        <p><a href="page4">Раздел 4: Графики</a></p>
        <p><a href="page5">Раздел 5: Журнал событий</a></p>
        <p><a href="page6">Раздел 6: Экспорт данных</a></p>
        """
        super().__init__(parent_window, title="Раздел 3: Работа с данными", content=content)

class HelpPage4(HelpPageBase):
    def __init__(self, parent_window):
        content = """
        <h1>Раздел 4: Графики</h1>
        <p>Информация о визуализации данных.</p>
        <p><b>Описание графиков:</b></p>
        <ul>
            <li>График "Выходное Давление"</li>
            <li>График "Входное/Выходное Между Регуляторами"</li>
        </ul>
        <p>Возможности:</p>
        <ul>
            <li>Настройка видимости линий</li>
            <li>Экспорт в Word</li>
        </ul>
        <p>Другие разделы:</p>
        <p><a href="page1">Раздел 1: Обзор</a></p>
        <p><a href="page2">Раздел 2: Настройка Modbus</a></p>
        <p><a href="page3">Раздел 3: Работа с данными</a></p>
        <p><a href="page5">Раздел 5: Журнал событий</a></p>
        <p><a href="page6">Раздел 6: Экспорт данных</a></p>
        """
        super().__init__(parent_window, title="Раздел 4: Графики", content=content)

class HelpPage5(HelpPageBase):
    def __init__(self, parent_window):
        content = """
        <h1>Раздел 5: Журнал событий</h1>
        <p>Здесь вы можете просмотреть журнал событий вашей программы.</p>
        <p><b>Функции журнала:</b></p>
        <ul>
            <li>Просмотр логов</li>
            <li>Очистка логов</li>
        </ul>
        <p>Для получения дополнительной информации:</p>
        <p><a href="page1">Раздел 1: Обзор</a></p>
        <p><a href="page2">Раздел 2: Настройка Modbus</a></p>
        <p><a href="page3">Раздел 3: Работа с данными</a></p>
        <p><a href="page4">Раздел 4: Графики</a></p>
        <p><a href="page6">Раздел 6: Экспорт данных</a></p>
        """
        super().__init__(parent_window, title="Раздел 5: Журнал событий", content=content)

class HelpPage6(HelpPageBase):
    def __init__(self, parent_window):
        content = """
        <h1>Раздел 6: Экспорт данных</h1>
        <p>Информация о возможностях экспорта данных.</p>
        <p><b>Типы экспорта:</b></p>
        <ul>
            <li>Экспорт графиков в формат Word (.docx)</li>
            <li>Экспорт табличных данных в формат Excel (.xlsx)</li>
        </ul>
        <p>Для подробностей:</p>
        <p><a href="page1">Раздел 1: Обзор</a></p>
        <p><a href="page2">Раздел 2: Настройка Modbus</a></p>
        <p><a href="page3">Раздел 3: Работа с данными</a></p>
        <p><a href="page4">Раздел 4: Графики</a></p>
        <p><a href="page5">Раздел 5: Журнал событий</a></p>
        """
        super().__init__(parent_window, title="Раздел 6: Экспорт данных", content=content)


class HelpWindow(QMainWindow):
    """ Главное окно справки """
    def __init__(self, parent_main_window):
        super().__init__()
        self.setWindowTitle("Справка")
        self.setGeometry(100, 100, 800, 600) # Размер окна справки
        self.parent_main_window = parent_main_window # Ссылка на главное окно приложения

        self.central_widget = QWidget()
        self.setCentralWidget(self.central_widget)
        self.layout = QVBoxLayout(self.central_widget)

        # Словарь для хранения страниц справки
        self.pages = {}
        self.current_page_widget = None

        self.setup_pages()
        self.show_page("page1") # Показываем первую страницу по умолчанию

        # Важно: Устанавливаем свойство, чтобы QLabel обрабатывал ссылки
        # Эта настройка должна быть сделана *после* установки текста
        # self.current_page_widget.text_label.setOpenExternalLinks(True) # Делаем это в set_html_content_with_links

    def setup_pages(self):
        """ Создает и регистрирует все страницы справки """
        self.pages = {
            "page1": HelpPage1(self),
            "page2": HelpPage2(self),
            "page3": HelpPage3(self),
            "page4": HelpPage4(self),
            "page5": HelpPage5(self),
            "page6": HelpPage6(self)
        }

        # Подключаем сигнал 'back_requested' каждой страницы к методу show_main_page
        for page in self.pages.values():
            page.back_requested.connect(lambda: self.show_page("page1")) # Возврат на главную страницу

    def show_page(self, page_key):
        """ Показывает страницу справки по ключу """
        if page_key in self.pages:
            # Удаляем предыдущую страницу, если она есть
            if self.current_page_widget:
                self.layout.removeWidget(self.current_page_widget)
                self.current_page_widget.hide()

            self.current_page_widget = self.pages[page_key]
            self.layout.addWidget(self.current_page_widget)
            self.current_page_widget.show()

            # Обрабатываем клики по ссылкам <a href="...">
            # Если ссылка начинается с "page", переходим на соответствующую страницу.
            # Если ссылка "back", переходим на главную страницу.
            self.current_page_widget.text_label.linkActivated.connect(self.handle_link_click)
            # Убедимся, что ссылки внутри QLabel работают
            self.current_page_widget.text_label.setOpenExternalLinks(False) # Мы будем обрабатывать сами

        else:
            print(f"Ошибка: Страница справки с ключом '{page_key}' не найдена.")

    def handle_link_click(self, link):
        """ Обработчик кликов по ссылкам в QLabel """
        print(f"Ссылка нажата: {link}")
        if link == "back" or link == "page1": # "back" или "page1" ведет на главную страницу
            self.show_page("page1")
        elif link.startswith("page"): # Если ссылка указывает на другую страницу справки
            self.show_page(link)

    def closeEvent(self, event):
        """ Переопределяем метод закрытия окна """
        print("Окно справки закрыто.")
        # Здесь можно добавить очистку ресурсов, если необходимо
        event.accept() # Принимаем событие закрытия


class RegisterSettingsWindow(QDialog):
    registers_updated = pyqtSignal()

    def __init__(self, parent=None, log_window=None, current_session_id=None):
        super().__init__(parent)
        self.setWindowTitle("Настройки Регистров")
        self.resize(800, 700) # Увеличил размер окна

        self.log_window = log_window
        self.current_session_id = current_session_id

        self.registers_data = {} # Будет хранить {'0': {'name': '', 'address': '', 'coeffs': {...}}, ...}
        self.register_widgets = {} # Хранит виджеты для каждого регистра {'0': {'name_input': QLineEdit, 'address_input': QLineEdit, 'coeffs': {...}}, ...}

        self.max_registers = 8 # Увеличиваем до 8
        self.normal_registers_count = 4 # Первые 4 - обычные
        self.extended_registers_count = self.max_registers - self.normal_registers_count # Оставшиеся - расширенные

        self.coeff_labels_map = {
            'general': "Первый коэффициент:",
            'sensor': "Максимальный диапазон датчика в кг*100:",
            'negative': "Второй коэффициент:"
        }
        self.coeff_keys_map = {
            'general': 'general_coeff',
            'sensor': 'sensor_coeff',
            'negative': 'negative_coeff'
        }

        self.init_ui()
        self.load_and_display_registers()

    def init_ui(self):
        """Инициализирует UI элементы окна."""
        main_layout = QVBoxLayout(self)
        self.setLayout(main_layout)

        self.header_label = QLabel("<h3>Настройки Регистров</h3>")
        self.header_label.setAlignment(Qt.AlignCenter)
        main_layout.addWidget(self.header_label)

        # --- Контейнер для строк регистров ---
        self.registers_container_widget = QWidget()
        self.registers_container_layout = QVBoxLayout(self.registers_container_widget)
        self.registers_container_layout.setAlignment(Qt.AlignTop) # Выравниваем по верхнему краю
        main_layout.addWidget(self.registers_container_widget)

        # --- Разделитель для обычных и расширенных регистров ---
        self.separator_frame = QFrame()
        self.separator_frame.setFrameShape(QFrame.HLine)
        self.separator_frame.setFrameShadow(QFrame.Sunken)
        self.registers_container_layout.addWidget(self.separator_frame)

        self.separator_label = QLabel(f"Расширенные регистры (с {self.normal_registers_count + 1} по {self.max_registers})")
        self.separator_label.setAlignment(Qt.AlignCenter)
        self.separator_label.setStyleSheet("font-style: italic; color: grey;")
        self.registers_container_layout.addWidget(self.separator_label)

        # --- Кнопка "Добавить регистр" ---
        self.add_register_button = QPushButton("Добавить регистр")
        self.add_register_button.clicked.connect(self.add_register_input_row)
        main_layout.addWidget(self.add_register_button)

        # --- Кнопки "Сохранить" и "Отмена" ---
        self.button_box = QDialogButtonBox(
            QDialogButtonBox.Ok | QDialogButtonBox.Cancel
        )
        self.button_box.accepted.connect(self.save_registers)
        self.button_box.rejected.connect(self.reject)
        main_layout.addWidget(self.button_box)

    def clear_register_rows(self):
        """Очищает все строки ввода регистров и связанные виджеты."""
        # Удаляем виджеты из layout'а контейнера
        while self.registers_container_layout.count():
            item = self.registers_container_layout.takeAt(0)
            widget = item.widget()
            if widget:
                widget.deleteLater()
            else: # Если это layout (например, QHBoxLayout для строки)
                layout = item.layout()
                if layout:
                    while layout.count():
                        sub_item = layout.takeAt(0)
                        sub_widget = sub_item.widget()
                        if sub_widget:
                            sub_widget.deleteLater()
                    layout.deleteLater()

        self.register_widgets.clear()
        self.registers_data.clear() # Очищаем данные

    def load_registers(self):
        """Загружает данные регистров из JSON файла."""
        if not os.path.exists(REGISTERS_FILE):
            self.registers_data = {}
            # Создаем пустые данные для первых 4 регистров, если файл не существует
            for i in range(self.normal_registers_count):
                self.registers_data[str(i)] = self.get_default_register_data()
            # Добавляем пустые для расширенных, если они есть
            for i in range(self.normal_registers_count, self.max_registers):
                self.registers_data[str(i)] = self.get_default_register_data()
            return

        try:
            with open(REGISTERS_FILE, 'r', encoding='utf-8') as f:
                data = json.load(f)
                if not isinstance(data, dict):
                    self.registers_data = {}
                    return

                loaded_data = {}
                # Сначала загружаем существующие данные, сортируя по ключу
                sorted_keys = sorted([k for k in data.keys() if k.isdigit()])

                # Загружаем обычные регистры (первые 4)
                for i in range(self.normal_registers_count):
                    idx_str = str(i)
                    if idx_str in sorted_keys:
                        entry = data[idx_str]
                        if isinstance(entry, dict):
                           loaded_data[idx_str] = self.process_loaded_entry(entry)
                        else:
                           loaded_data[idx_str] = self.get_default_register_data()
                    else:
                        loaded_data[idx_str] = self.get_default_register_data()

                # Загружаем расширенные регистры
                for i in range(self.normal_registers_count, self.max_registers):
                    idx_str = str(i)
                    if idx_str in sorted_keys:
                        entry = data[idx_str]
                        if isinstance(entry, dict):
                           loaded_data[idx_str] = self.process_loaded_entry(entry)
                        else:
                           loaded_data[idx_str] = self.get_default_register_data()
                    else:
                        loaded_data[idx_str] = self.get_default_register_data()

                self.registers_data = loaded_data

        except (json.JSONDecodeError, IOError, TypeError) as e:
            self.log_message(f"Ошибка загрузки {REGISTERS_FILE}: {e}", context="RegisterSettings")
            self.registers_data = {}
            # Создаем пустые данные, если произошла ошибка
            for i in range(self.max_registers):
                self.registers_data[str(i)] = self.get_default_register_data()

    def get_default_register_data(self):
        """Возвращает структуру данных по умолчанию для одного регистра."""
        return {
            'name': '',
            'address': '',
            'coeffs': {
                'general_coeff': '',
                'sensor_coeff': '',
                'negative_coeff': ''
            }
        }

    def process_loaded_entry(self, entry):
        """Обрабатывает загруженную запись регистра, добавляя коэффициенты по умолчанию, если их нет."""
        processed = self.get_default_register_data() # Начинаем с пустой структуры
        processed['name'] = str(entry.get('name', ''))
        processed['address'] = str(entry.get('address', ''))

        loaded_coeffs = entry.get('coeffs', {})
        if isinstance(loaded_coeffs, dict):
            processed['coeffs']['general_coeff'] = str(loaded_coeffs.get('general_coeff', ''))
            processed['coeffs']['sensor_coeff'] = str(loaded_coeffs.get('sensor_coeff', ''))
            processed['coeffs']['negative_coeff'] = str(loaded_coeffs.get('negative_coeff', ''))
        return processed

    def load_and_display_registers(self):
        """Загружает данные и отображает строки регистров."""
        self.clear_register_rows()
        self.load_registers()

        # Создаем строки на основе загруженных данных
        for i in range(self.max_registers):
            idx_str = str(i)
            data = self.registers_data.get(idx_str)
            if data:
                self.add_register_input_row(
                    index_str=idx_str,
                    initial_data=data # Передаем весь словарь данных
                )
        self.update_add_button_state()

    def add_register_input_row(self, index_str=None, initial_data=None):
        """Добавляет строку ввода для имени, адреса и коэффициентов регистра."""

        if len(self.register_widgets) >= self.max_registers:
            self.log_message(f"Достигнуто максимальное количество регистров ({self.max_registers}).", context="RegisterSettings")
            self.add_register_button.setEnabled(False)
            self.add_register_button.setText("Максимум регистров достигнуто")
            return

        # --- Определение индекса ---
        if index_str is None:
            # Находим следующий доступный индекс (строковый)
            used_indices = set(self.registers_data.keys())
            new_index = 0
            while str(new_index) in used_indices:
                new_index += 1
            index_str = str(new_index)
            # Добавляем в словарь данных, если это новая строка
            self.registers_data[index_str] = self.get_default_register_data()
            initial_data = self.registers_data[index_str]
        elif initial_data is None:
            # Если индекс передан, но данные не предоставлены (например, при загрузке, если ключ был, а значение нет)
            initial_data = self.registers_data.get(index_str, self.get_default_register_data())


        # --- Создание виджетов для строки ---
        row_layout = QHBoxLayout()
        row_layout.setContentsMargins(0, 5, 0, 5) # Небольшие отступы сверху/снизу для строк

        # 1. Индекс регистра (для отображения)
        index_label = QLabel(f"{int(index_str) + 1}.") # Начинаем с 1
        index_label.setFixedWidth(30)
        index_label.setAlignment(Qt.AlignCenter)
        row_layout.addWidget(index_label)

        # 2. Поля ввода имени и адреса
        # Используем QWidget и QGridLayout для группировки полей имени/адреса
        input_group_widget = QWidget()
        input_group_layout = QGridLayout(input_group_widget)
        input_group_layout.setContentsMargins(0,0,0,0) # Убираем отступы у grid layout
        input_group_layout.setHorizontalSpacing(5)
        input_group_layout.setVerticalSpacing(2)

        # Имя регистра
        name_label = QLabel("Имя:")
        name_input = QLineEdit(str(initial_data.get('name', '')))
        name_input.setPlaceholderText("Имя")
        name_input.setMinimumWidth(100)
        input_group_layout.addWidget(name_label, 0, 0)
        input_group_layout.addWidget(name_input, 0, 1)

        # Адрес регистра
        address_label = QLabel("Адрес:")
        address_input = QLineEdit(str(initial_data.get('address', '')))
        address_input.setPlaceholderText("Адрес")
        address_input.setMinimumWidth(80)
        input_group_layout.addWidget(address_label, 1, 0)
        input_group_layout.addWidget(address_input, 1, 1)

        row_layout.addWidget(input_group_widget)


        # 3. Коэффициенты
        coeffs_layout = QHBoxLayout()
        coeffs_widget = QWidget() # Контейнер для коэффициентов
        coeffs_widget.setLayout(coeffs_layout)
        coeffs_widget.setFixedWidth(550) # Примерная ширина для коэффициентов

        for key, label_text in self.coeff_labels_map.items():
            coeff_key = self.coeff_keys_map[key]
            initial_value = initial_data['coeffs'].get(coeff_key, '')

            coeff_container = QWidget()
            coeff_row_layout = QVBoxLayout(coeff_container)
            coeff_row_layout.setContentsMargins(0,0,0,0)
            coeff_row_layout.setSpacing(2)

            coeff_label = QLabel(label_text)
            coeff_label.setStyleSheet("font-size: 9pt;")
            coeff_input = QLineEdit(str(initial_value))
            coeff_input.setPlaceholderText("Число")
            coeff_input.setMinimumWidth(80) # Фиксированная ширина для полей ввода коэффициентов
            coeff_input.setStyleSheet("font-size: 10pt;") # Уменьшаем шрифт для коэффициентов

            coeff_row_layout.addWidget(coeff_label)
            coeff_row_layout.addWidget(coeff_input)

            coeffs_layout.addWidget(coeff_container)

            # Сохраняем виджеты коэффициентов
            if 'coeffs_inputs' not in self.register_widgets.setdefault(index_str, {}):
                self.register_widgets[index_str]['coeffs_inputs'] = {}
            self.register_widgets[index_str]['coeffs_inputs'][key] = coeff_input

        row_layout.addWidget(coeffs_widget)


        # 4. Кнопка удаления
        remove_button = QPushButton("X")
        remove_button.setFixedSize(30, 30) # Делаем кнопку квадратной
        remove_button.clicked.connect(lambda _, idx=index_str: self.remove_register_row(idx))
        row_layout.addWidget(remove_button)


        # --- Сохраняем виджеты ---
        self.register_widgets[index_str]['name_input'] = name_input
        self.register_widgets[index_str]['address_input'] = address_input
        self.register_widgets[index_str]['layout_item'] = self.registers_container_layout.addLayout(row_layout) # Сохраняем item для удаления

        # --- Обновляем состояние кнопки "Добавить регистр" ---
        self.update_add_button_state()

        # --- Визуальное разделение ---
        # Добавляем разделитель после 4-го обычного регистра, если он еще не добавлен
        if int(index_str) == self.normal_registers_count - 1 and self.normal_registers_count < self.max_registers:
            # Создаем фрейм-разделитель
            separator = QFrame()
            separator.setFrameShape(QFrame.HLine)
            separator.setFrameShadow(QFrame.Sunken)
            separator.setContentsMargins(0, 5, 0, 5)
            self.registers_container_layout.addWidget(separator)

            # Добавляем метку для расширенных регистров
            extended_label = QLabel(f"Расширенные регистры (с {self.normal_registers_count + 1} по {self.max_registers})")
            extended_label.setAlignment(Qt.AlignCenter)
            extended_label.setStyleSheet("font-style: italic; color: grey;")
            extended_label.setContentsMargins(0, 0, 0, 5)
            self.registers_container_layout.addWidget(extended_label)


    def remove_register_row(self, index_str):
        """Удаляет строку ввода регистра по ее индексу."""
        if index_str not in self.register_widgets:
            self.log_message(f"Widget for index {index_str} not found.", context="RegisterSettings")
            return

        # Получаем item layout'а строки, чтобы удалить его из основного layout'а
        layout_item_to_remove = self.register_widgets[index_str].get('layout_item')
        if layout_item_to_remove:
            self.registers_container_layout.takeAt(self.registers_container_layout.indexOf(layout_item_to_remove))
            # Удаляем сам layout строки
            layout_item_to_remove.layout().deleteLater()


        # Удаляем виджеты из памяти
        widgets = self.register_widgets[index_str]
        for widget in widgets.values():
            if isinstance(widget, QLineEdit):
                widget.deleteLater()
            elif isinstance(widget, dict): # Это 'coeffs_inputs'
                for coeff_input in widget.values():
                    coeff_input.deleteLater()

        del self.register_widgets[index_str]
        if index_str in self.registers_data:
            del self.registers_data[index_str]

        self.update_add_button_state()

    def update_add_button_state(self):
        """Обновляет состояние кнопки 'Добавить регистр'."""
        if len(self.register_widgets) >= self.max_registers:
            self.add_register_button.setEnabled(False)
            self.add_register_button.setText(f"Максимум ({self.max_registers}) регистров достигнуто")
        else:
            self.add_register_button.setEnabled(True)
            self.add_register_button.setText("Добавить регистр")

    def validate_input(self):
        """Проверяет корректность введенных данных."""
        is_valid = True
        error_messages = []

        # Очищаем предыдущие стили ошибок
        for index_str, widgets in self.register_widgets.items():
            widgets['name_input'].setStyleSheet("")
            widgets['address_input'].setStyleSheet("")
            if 'coeffs_inputs' in widgets:
                for coeff_input in widgets['coeffs_inputs'].values():
                    coeff_input.setStyleSheet("")

        # Проверяем каждый регистр
        for index_str, widgets in self.register_widgets.items():
            reg_name = widgets['name_input'].text().strip()
            reg_address = widgets['address_input'].text().strip()
            coeffs_inputs = widgets['coeffs_inputs']

            # Проверка адреса
            if reg_address and not reg_address.isdigit():
                widgets['address_input'].setStyleSheet("background-color: #FFCCCC;") # Красный фон
                error_messages.append(f"Адрес регистра '{reg_name or index_str}' должен быть числом.")
                is_valid = False

            # Проверка коэффициентов
            for key, coeff_input in coeffs_inputs.items():
                coeff_value = coeff_input.text().strip()
                if coeff_value and not (coeff_value.replace('.', '', 1).replace('-', '', 1).isdigit()): # Проверка на число (включая отрицательные и десятичные)
                    coeff_input.setStyleSheet("background-color: #FFCCCC;")
                    coeff_label = self.coeff_labels_map.get(key, key)
                    error_messages.append(f"Коэффициент '{coeff_label}' для регистра '{reg_name or index_str}' должен быть числом.")
                    is_valid = False

        if not is_valid:
            # Отображаем все ошибки пользователю
            # Здесь можно использовать QMessageBox
            # from PyQt5.QtWidgets import QMessageBox
            # QMessageBox.warning(self, "Ошибка ввода", "\n".join(error_messages))
            self.log_message("Найдены ошибки ввода:\n" + "\n".join(error_messages), context="RegisterSettings")
            pass # Продолжаем, чтобы показать ошибки, но не сохраняем

        return is_valid

    def save_registers(self):
        """Сохраняет введенные данные регистров в JSON файл."""
        if not self.validate_input():
            return # Прерываем сохранение, если есть ошибки

        updated_registers = {}
        for index_str, widgets in self.register_widgets.items():
            reg_name = widgets['name_input'].text().strip()
            reg_address = widgets['address_input'].text().strip()
            coeffs = {}
            for key, coeff_input in widgets['coeffs_inputs'].items():
                coeffs[self.coeff_keys_map[key]] = coeff_input.text().strip()

            # Сохраняем регистр, только если есть имя ИЛИ адрес
            if reg_name or reg_address:
                updated_registers[index_str] = {
                    'name': reg_name,
                    'address': reg_address,
                    'coeffs': coeffs
                }

        self.registers_data = updated_registers

        try:
            with open(REGISTERS_FILE, 'w', encoding='utf-8') as f:
                json.dump(self.registers_data, f, ensure_ascii=False, indent=4)
            self.log_message(f"Данные регистров сохранены в {REGISTERS_FILE}", context="RegisterSettings")
            self.accept() # Закрываем диалог с кодом "OK"
        except IOError as e:
            self.log_message(f"Ошибка сохранения {REGISTERS_FILE}: {e}", context="RegisterSettings")
            # Здесь можно показать QMessageBox об ошибке сохранения
            pass

    def reject(self):
        """Переопределяем метод reject для корректного закрытия."""
        # Можно добавить проверку на несохраненные изменения перед закрытием
        super().reject() # Закрываем диалог с кодом "Cancel"

    def log_message(self, message, level="INFO", context="Unknown", session_key=None):
        """Вспомогательный метод для логирования."""
        if self.log_window:
            if session_key is None:
                session_key = self.current_session_id if self.current_session_id else self.log_window.NO_SESSION_KEY
            self.log_window.log_message(message, level, context, session_key=session_key)


class Application(QObject): # Теперь это не QWidget, а класс с логикой
    data_collected = pyqtSignal(object)
    # Сигнал, когда Application закрывается (успешно или досрочно)
    application_closed = pyqtSignal()

    def __init__(self, main_window, app_instance):
        """
        Инициализация класса Application.
        :param parent_window: Виджет PyQt (например, QWidget или QMainWindow),
                              на котором будут размещены элементы управления Application.
        :param app_instance: Экземпляр QApplication.
        """
        super().__init__()
        self._main_window = main_window
        self._app_instance = app_instance
        self.data = {}
        self.saved_profiles = []

        # Настройки окна (заголовок, геометрия) теперь лучше делать в MainWindow
        # или передавать параметры сюда. Здесь устанавливаем только базовые вещи.
        self.saved_params_file = SAVED_PARAMS_FILE
        self.load_saved_profiles()

        # Создаем основной контейнер (QWidget) для виджетов Application
        self.frame = QWidget()
        self.frame.setWindowTitle('Анкета для испытаний')
        self.layout = QVBoxLayout(self.frame) # Используем QVBoxLayout
        self.layout.setAlignment(Qt.AlignCenter) # Центрируем элементы
        self.frame.setLayout(self.layout)

        # Устанавливаем иконку для главного окна (если она есть)
        if os.path.exists(ICON_APP_PATH):
            self.parent_window.setWindowIcon(QIcon(ICON_APP_PATH))

        # Открываем окно выбора профиля
        self.create_profile_selection()
        self.frame.closeEvent = self.on_close_event

    def show(self):  # Метод в классе Application
        """Показывает виджет Application."""
        print("Application logic: Показываем окно Application.")
        self.frame.show()  # <-- Правильный вызов

    def hide(self):
        """Скрывает виджет-контейнер Application."""
        if self.frame:
            print("Application logic: Скрываем виджет-контейнер.")
            self.frame.hide()

    def load_saved_profiles(self):
        if os.path.exists(self.saved_params_file):
            try:
                with open(self.saved_params_file, 'r', encoding='utf-8') as f:
                    loaded_data = json.load(f)
                    # Убедимся, что загруженные данные - это список
                    if isinstance(loaded_data, list):
                        self.saved_profiles = loaded_data
                    else:
                        # Если файл содержит что-то другое (например, словарь),
                        # преобразуем его в список, если это возможно и логично.
                        # Например, если это словарь, где ключи - ID, а значения - профили:
                        if isinstance(loaded_data, dict):
                            self.saved_profiles = list(loaded_data.values())  # Берем только значения (профили)
                        else:
                            # Если формат файла не соответствует ожиданиям,
                            # откатываемся к пустому списку и выводим предупреждение.
                            print(
                                f"Предупреждение: Файл {self.saved_params_file} содержит некорректный формат данных. Ожидался список.")
                            self.saved_profiles = []
            except (json.JSONDecodeError, FileNotFoundError):
                self.saved_profiles = []  # Пустой список при ошибке чтения/файла
        else:
            self.saved_profiles = []

    def clear_frame_widgets(self):
        # Удаляем все виджеты из layout контейнера self.frame
        while self.layout.count():
            item = self.layout.takeAt(0)
            widget = item.widget()
            if widget:
                widget.deleteLater()

    def build_profile_labels(self, profiles):
        labels = []
        for profile in profiles:
            customer = profile.get("Имя Заказчика") or profile.get("Имя заказчика") or ""
            tz = profile.get("Номер ТЗ") or profile.get("Номер TZ") or ""
            protocol_num = profile.get('Номер протокола', '')
            opl_num = profile.get('Номер Опросного листа', '')
            label_text = f"Заказчик: {customer}, ТЗ: {tz}, Прот: {protocol_num}, ОЛ: {opl_num}"
            labels.append(label_text)
        return labels

    def start_input(self):
        """Начинает процесс ввода данных, отображая начальный экран."""
        self.clear_frame_widgets()
        self.data = {}  # Сбрасываем данные при начале нового ввода
        self.create_profile_selection()
        self.parent_widget.show()  # Показываем виджет-контейнер Application

    def create_profile_selection(self):
        self.clear_frame_widgets() # Очищаем предыдущие виджеты

        # Заголовок
        title_label = QLabel("Выберите профиль или создайте новый")
        title_label.setAlignment(Qt.AlignCenter)
        title_label.setStyleSheet("font-size: 16px; margin-bottom: 15px;")
        self.layout.addWidget(title_label)

        if self.saved_profiles:
            profile_labels = self.build_profile_labels(self.saved_profiles)
            self.profile_combobox = QComboBox(self.frame)
            self.profile_combobox.addItems(profile_labels)
            self.profile_combobox.setMinimumWidth(350)
            self.layout.addWidget(self.profile_combobox, alignment=Qt.AlignCenter)

            self.btn_load_profile = QPushButton("Загрузить профиль", self.frame)
            self.btn_load_profile.clicked.connect(self.load_profile_from_selection)
            self.btn_load_profile.setMinimumWidth(150)
            self.layout.addWidget(self.btn_load_profile, alignment=Qt.AlignCenter)
        else:
            no_profiles_label = QLabel("Нет сохранённых профилей")
            no_profiles_label.setAlignment(Qt.AlignCenter)
            no_profiles_label.setStyleSheet("color: gray;")
            self.layout.addWidget(no_profiles_label, alignment=Qt.AlignCenter)

        self.btn_create_new_profile = QPushButton("Создать новый профиль", self.frame)
        self.btn_create_new_profile.clicked.connect(self.create_new_profile)
        self.btn_create_new_profile.setMinimumWidth(200)
        self.layout.addWidget(self.btn_create_new_profile, alignment=Qt.AlignCenter)

        self.layout.addStretch(1) # Растягиваем вниз

    def load_profile_from_selection(self):
        if not self.saved_profiles: return
        index = self.profile_combobox.currentIndex()
        if index < 0: return
        self.data = self.saved_profiles[index]
        self.clear_frame_widgets() # Очищаем экран выбора профиля
        self.create_step1() # Начинаем ввод данных с первого шага

    def create_new_profile(self):
        self.data = {} # Очищаем данные для нового профиля
        self.clear_frame_widgets() # Очищаем экран выбора профиля
        self.create_step1() # Начинаем ввод данных с первого шага

    # --- Методы для ввода данных (аналогичные Tkinter, но с PyQt виджетами) ---

    def create_step1(self):
        self.clear_frame_widgets()
        # ... (код аналогичный вашему Tkinter, но с QLabel, QLineEdit, QPushButton) ...
        # Пример:
        lbl_protocol = QLabel("Введите тип регулятора давления:")
        lbl_protocol.setAlignment(Qt.AlignCenter)
        self.layout.addWidget(lbl_protocol)

        self.entry_protocol = QLineEdit(self.frame)
        self.entry_protocol.setMinimumWidth(250)
        self.entry_protocol.setAlignment(Qt.AlignCenter)
        if self.data and 'Тип регулятора давления' in self.data: # Проверяем, есть ли данные
             self.entry_protocol.setText(str(self.data['Тип регулятора давления']))
        self.layout.addWidget(self.entry_protocol, alignment=Qt.AlignCenter)

        btn_next = QPushButton("Далее", self.frame)
        btn_next.setMinimumWidth(150)
        btn_next.clicked.connect(self.next_step1)
        self.layout.addWidget(btn_next, alignment=Qt.AlignCenter)

        self.layout.addStretch(1)

    def next_step1(self):
        self.data['Тип регулятора давления'] = self.entry_protocol.text()
        self.create_step2() # Переход к следующему шагу

    def create_step2(self):
        self.clear_frame_widgets()
        # ... (аналогично для Шага 2: Опросный лист) ...
        lbl_opl = QLabel("Введите номер протокола:")
        lbl_opl.setAlignment(Qt.AlignCenter)
        self.layout.addWidget(lbl_opl)

        self.entry_opl = QLineEdit(self.frame)
        self.entry_opl.setMinimumWidth(250)
        self.entry_opl.setAlignment(Qt.AlignCenter)
        if self.data and 'Номер протокола' in self.data:
            self.entry_opl.setText(str(self.data['Номер протокола']))
        self.layout.addWidget(self.entry_opl, alignment=Qt.AlignCenter)

        btn_next = QPushButton("Далее", self.frame)
        btn_next.setMinimumWidth(150)
        btn_next.clicked.connect(self.next_step2)
        self.layout.addWidget(btn_next, alignment=Qt.AlignCenter)

        self.layout.addStretch(1)

    def next_step2(self):
        self.data['Номер протокола'] = self.entry_opl.text()
        self.create_step3()

    def create_step3(self):
        self.clear_frame_widgets()
        # ... (аналогично для Шага 3: ТЗ) ...
        lbl_tz = QLabel("Введите ДУ Регулятора:")
        lbl_tz.setAlignment(Qt.AlignCenter)
        self.layout.addWidget(lbl_tz)

        self.entry_tz = QLineEdit(self.frame)
        self.entry_tz.setMinimumWidth(250)
        self.entry_tz.setAlignment(Qt.AlignCenter)
        if self.data and 'ДУ Регулятора' in self.data:
            self.entry_tz.setText(str(self.data['ДУ Регулятора']))
        self.layout.addWidget(self.entry_tz, alignment=Qt.AlignCenter)

        btn_next = QPushButton("Далее", self.frame)
        btn_next.setMinimumWidth(150)
        btn_next.clicked.connect(self.next_step3)
        self.layout.addWidget(btn_next, alignment=Qt.AlignCenter)

        self.layout.addStretch(1)

    def next_step3(self):
        self.data['ДУ Регулятора'] = self.entry_tz.text()
        self.create_step7()

    def create_step7(self):
        self.clear_frame_widgets()
        # ... (аналогично для Шага 4: Имя Заказчика) ...
        shiphr_iz = QLabel("Введите Исполнение модуля:")
        shiphr_iz.setAlignment(Qt.AlignCenter)
        self.layout.addWidget(shiphr_iz)

        self.shiphr_izz = QLineEdit(self.frame)
        self.shiphr_izz.setMinimumWidth(250)
        self.shiphr_izz.setAlignment(Qt.AlignCenter)
        if self.data and 'Исполнение модуля' in self.data:
            self.shiphr_izz.setText(str(self.data['Исполнение модуля']))
        self.layout.addWidget(self.shiphr_izz, alignment=Qt.AlignCenter)

        btn_next = QPushButton("Далее", self.frame)
        btn_next.setMinimumWidth(150)
        btn_next.clicked.connect(self.next_step7)
        self.layout.addWidget(btn_next, alignment=Qt.AlignCenter)

        self.layout.addStretch(1)

    def next_step7(self):
        self.data['Исполнение модуля'] = self.shiphr_izz.text()
        # Проверяем, нужно ли открывать Шаг 6 или сразу завершать
        # (В вашем Tkinter коде был переход create_step6, подразумеваем, что он нужен)
        self.create_step8()

    def create_step8(self):
        self.clear_frame_widgets()
        # ... (аналогично для Шага 4: Имя Заказчика) ...
        shiphr12_iz = QLabel("Введите Заводской № ред-го уст-ва:")
        shiphr12_iz.setAlignment(Qt.AlignCenter)
        self.layout.addWidget(shiphr12_iz)

        self.shiphr12_izz = QLineEdit(self.frame)
        self.shiphr12_izz.setMinimumWidth(250)
        self.shiphr12_izz.setAlignment(Qt.AlignCenter)
        if self.data and 'Заводской № ред-го уст-ва' in self.data:
            self.shiphr12_izz.setText(str(self.data['Заводской № ред-го уст-ва']))
        self.layout.addWidget(self.shiphr12_izz, alignment=Qt.AlignCenter)

        btn_next = QPushButton("Далее", self.frame)
        btn_next.setMinimumWidth(150)
        btn_next.clicked.connect(self.next_step8)
        self.layout.addWidget(btn_next, alignment=Qt.AlignCenter)

        self.layout.addStretch(1)

    def next_step8(self):
        self.data['Заводской № ред-го уст-ва'] = self.shiphr12_izz.text()
        # Проверяем, нужно ли открывать Шаг 6 или сразу завершать
        # (В вашем Tkinter коде был переход create_step6, подразумеваем, что он нужен)
        self.create_step5()

    def create_step5(self):
        self.clear_frame_widgets()
        # ... (аналогично для Шага 4: Имя Заказчика) ...
        namber_iz = QLabel("Введите Исполнение РУС-М:")
        namber_iz.setAlignment(Qt.AlignCenter)
        self.layout.addWidget(namber_iz)

        self.namber_izz = QLineEdit(self.frame)
        self.namber_izz.setMinimumWidth(250)
        self.namber_izz.setAlignment(Qt.AlignCenter)
        if self.data and 'Исполнение РУС-М' in self.data:
            self.namber_izz.setText(str(self.data['Исполнение РУС-М']))
        self.layout.addWidget(self.namber_izz, alignment=Qt.AlignCenter)

        btn_next = QPushButton("Далее", self.frame)
        btn_next.setMinimumWidth(150)
        btn_next.clicked.connect(self.next_step5)
        self.layout.addWidget(btn_next, alignment=Qt.AlignCenter)

        self.layout.addStretch(1)

    def next_step5(self):
        self.data['Исполнение РУС-М'] = self.namber_izz.text()
        # Проверяем, нужно ли открывать Шаг 6 или сразу завершать
        # (В вашем Tkinter коде был переход create_step6, подразумеваем, что он нужен)
        self.create_step9()

    def create_step9(self):
        self.clear_frame_widgets()
        # ... (аналогично для Шага 4: Имя Заказчика) ...
        namber31_iz = QLabel("Введите Заводской № РУС-М:")
        namber31_iz.setAlignment(Qt.AlignCenter)
        self.layout.addWidget(namber31_iz)

        self.namber31_izz = QLineEdit(self.frame)
        self.namber31_izz.setMinimumWidth(250)
        self.namber31_izz.setAlignment(Qt.AlignCenter)
        if self.data and 'Заводской № РУС-М' in self.data:
            self.namber31_izz.setText(str(self.data['Заводской № РУС-М']))
        self.layout.addWidget(self.namber31_izz, alignment=Qt.AlignCenter)

        btn_next = QPushButton("Далее", self.frame)
        btn_next.setMinimumWidth(150)
        btn_next.clicked.connect(self.next_step9)
        self.layout.addWidget(btn_next, alignment=Qt.AlignCenter)

        self.layout.addStretch(1)

    def next_step9(self):
        self.data['Заводской № РУС-М'] = self.namber31_izz.text()
        if self.data['Тип регулятора давления'] == 'РДП':
            self.create_step14()
        elif self.data['Тип регулятора давления'] == 'МСР РДП':
            self.create_step10()
        else:
            self.create_step10()

    def create_step10(self):
        self.clear_frame_widgets()
        # ... (аналогично для Шага 4: Имя Заказчика) ...
        namber311_iz = QLabel("Введите Заводской № 2-го редуцирующего устройства:")
        namber311_iz.setAlignment(Qt.AlignCenter)
        self.layout.addWidget(namber311_iz)

        self.namber311_izz = QLineEdit(self.frame)
        self.namber311_izz.setMinimumWidth(250)
        self.namber311_izz.setAlignment(Qt.AlignCenter)
        if self.data and 'Заводской № 2-го редуцирующего устройства' in self.data:
            self.namber311_izz.setText(str(self.data['Заводской № 2-го редуцирующего устройства']))
        self.layout.addWidget(self.namber311_izz, alignment=Qt.AlignCenter)

        btn_next = QPushButton("Далее", self.frame)
        btn_next.setMinimumWidth(150)
        btn_next.clicked.connect(self.next_step10)
        self.layout.addWidget(btn_next, alignment=Qt.AlignCenter)

        self.layout.addStretch(1)

    def next_step10(self):
        self.data['Заводской № 2-го редуцирующего устройства'] = self.namber311_izz.text()
        # Проверяем, нужно ли открывать Шаг 6 или сразу завершать
        # (В вашем Tkinter коде был переход create_step6, подразумеваем, что он нужен)
        self.create_step11()

    def create_step11(self):
        self.clear_frame_widgets()
        # ... (аналогично для Шага 4: Имя Заказчика) ...
        namber411_iz = QLabel("Введите Заводской № 2-го РУС-М:")
        namber411_iz.setAlignment(Qt.AlignCenter)
        self.layout.addWidget(namber411_iz)

        self.namber411_izz = QLineEdit(self.frame)
        self.namber411_izz.setMinimumWidth(250)
        self.namber411_izz.setAlignment(Qt.AlignCenter)
        if self.data and 'Заводской № 2-го РУС-М' in self.data:
            self.namber411_izz.setText(str(self.data['Заводской № 2-го РУС-М']))
        self.layout.addWidget(self.namber411_izz, alignment=Qt.AlignCenter)

        btn_next = QPushButton("Далее", self.frame)
        btn_next.setMinimumWidth(150)
        btn_next.clicked.connect(self.next_step11)
        self.layout.addWidget(btn_next, alignment=Qt.AlignCenter)

        self.layout.addStretch(1)

    def next_step11(self):
        self.data['Заводской № 2-го РУС-М'] = self.namber411_izz.text()
        # Проверяем, нужно ли открывать Шаг 6 или сразу завершать
        # (В вашем Tkinter коде был переход create_step6, подразумеваем, что он нужен)
        self.create_step12()

    def create_step12(self):
        self.clear_frame_widgets()
        # ... (аналогично для Шага 4: Имя Заказчика) ...
        namber511_iz = QLabel("Введите Заводской № фильтра:")
        namber511_iz.setAlignment(Qt.AlignCenter)
        self.layout.addWidget(namber511_iz)

        self.namber511_izz = QLineEdit(self.frame)
        self.namber511_izz.setMinimumWidth(250)
        self.namber511_izz.setAlignment(Qt.AlignCenter)
        if self.data and 'Заводской № фильтра' in self.data:
            self.namber511_izz.setText(str(self.data['Заводской № фильтра']))
        self.layout.addWidget(self.namber511_izz, alignment=Qt.AlignCenter)

        btn_next = QPushButton("Далее", self.frame)
        btn_next.setMinimumWidth(150)
        btn_next.clicked.connect(self.next_step12)
        self.layout.addWidget(btn_next, alignment=Qt.AlignCenter)

        self.layout.addStretch(1)

    def next_step12(self):
        self.data['Заводской № фильтра'] = self.namber511_izz.text()
        self.create_step4()

    def create_step16(self):
        self.clear_frame_widgets()
        # ... (аналогично для Шага 4: Имя Заказчика) ...
        namber16_iz = QLabel("Введите Шифр 2-го редуцирующего устройства:")
        namber16_iz.setAlignment(Qt.AlignCenter)
        self.layout.addWidget(namber16_iz)

        self.namber16_izz = QLineEdit(self.frame)
        self.namber16_izz.setMinimumWidth(250)
        self.namber16_izz.setAlignment(Qt.AlignCenter)
        if self.data and 'Шифр 2-го редуцирующего устройства' in self.data:
            self.namber16_izz.setText(str(self.data['Шифр 2-го редуцирующего устройства']))
        self.layout.addWidget(self.namber16_izz, alignment=Qt.AlignCenter)

        btn_next = QPushButton("Далее", self.frame)
        btn_next.setMinimumWidth(150)
        btn_next.clicked.connect(self.next_step16)
        self.layout.addWidget(btn_next, alignment=Qt.AlignCenter)

        self.layout.addStretch(1)

    def next_step16(self):
        self.data['Шифр 2-го редуцирующего устройства'] = self.namber16_izz.text()
        # Проверяем, нужно ли открывать Шаг 6 или сразу завершать
        # (В вашем Tkinter коде был переход create_step6, подразумеваем, что он нужен)
        self.create_step17()

    def create_step17(self):
        self.clear_frame_widgets()
        # ... (аналогично для Шага 4: Имя Заказчика) ...
        namber17_iz = QLabel("Введите Исполнениие 2-го редуцирующего устройства:")
        namber17_iz.setAlignment(Qt.AlignCenter)
        self.layout.addWidget(namber17_iz)

        self.namber17_izz = QLineEdit(self.frame)
        self.namber17_izz.setMinimumWidth(250)
        self.namber17_izz.setAlignment(Qt.AlignCenter)
        if self.data and 'Исполнение 2-го редуцирующего устройства' in self.data:
            self.namber17_izz.setText(str(self.data['Исполнение 2-го редуцирующего устройства']))
        self.layout.addWidget(self.namber17_izz, alignment=Qt.AlignCenter)

        btn_next = QPushButton("Далее", self.frame)
        btn_next.setMinimumWidth(150)
        btn_next.clicked.connect(self.next_step17)
        self.layout.addWidget(btn_next, alignment=Qt.AlignCenter)

        self.layout.addStretch(1)

    def next_step17(self):
        self.data['Исполнение 2-го редуцирующего устройства'] = self.namber17_izz.text()
        # Проверяем, нужно ли открывать Шаг 6 или сразу завершать
        # (В вашем Tkinter коде был переход create_step6, подразумеваем, что он нужен)
        self.create_step18()

    def create_step18(self):
        self.clear_frame_widgets()
        # ... (аналогично для Шага 4: Имя Заказчика) ...
        namber18_iz = QLabel("Введите Шифр 2-го командного устройства:")
        namber18_iz.setAlignment(Qt.AlignCenter)
        self.layout.addWidget(namber18_iz)

        self.namber18_izz = QLineEdit(self.frame)
        self.namber18_izz.setMinimumWidth(250)
        self.namber18_izz.setAlignment(Qt.AlignCenter)
        if self.data and 'Шифр 2-го командного устройства' in self.data:
            self.namber18_izz.setText(str(self.data['Шифр 2-го командного устройства']))
        self.layout.addWidget(self.namber18_izz, alignment=Qt.AlignCenter)

        btn_next = QPushButton("Далее", self.frame)
        btn_next.setMinimumWidth(150)
        btn_next.clicked.connect(self.next_step18)
        self.layout.addWidget(btn_next, alignment=Qt.AlignCenter)

        self.layout.addStretch(1)

    def next_step18(self):
        self.data['Шифр 2-го командного устройства'] = self.namber18_izz.text()
        # Проверяем, нужно ли открывать Шаг 6 или сразу завершать
        # (В вашем Tkinter коде был переход create_step6, подразумеваем, что он нужен)
        self.create_step19()

    def create_step19(self):
        self.clear_frame_widgets()
        # ... (аналогично для Шага 4: Имя Заказчика) ...
        namber19_iz = QLabel("Введите Исполнение 2-го командного устройства:")
        namber19_iz.setAlignment(Qt.AlignCenter)
        self.layout.addWidget(namber19_iz)

        self.namber19_izz = QLineEdit(self.frame)
        self.namber19_izz.setMinimumWidth(250)
        self.namber19_izz.setAlignment(Qt.AlignCenter)
        if self.data and 'Исполнение 2-го командного устройства' in self.data:
            self.namber19_izz.setText(str(self.data['Исполнение 2-го командного устройства']))
        self.layout.addWidget(self.namber19_izz, alignment=Qt.AlignCenter)

        btn_next = QPushButton("Далее", self.frame)
        btn_next.setMinimumWidth(150)
        btn_next.clicked.connect(self.next_step19)
        self.layout.addWidget(btn_next, alignment=Qt.AlignCenter)

        self.layout.addStretch(1)

    def next_step19(self):
        self.data['Исполнение 2-го командного устройства'] = self.namber19_izz.text()
        # Проверяем, нужно ли открывать Шаг 6 или сразу завершать
        # (В вашем Tkinter коде был переход create_step6, подразумеваем, что он нужен)
        self.create_step20()

    def create_step20(self):
        self.clear_frame_widgets()
        # ... (аналогично для Шага 4: Имя Заказчика) ...
        namber20_iz = QLabel("Введите шифр катушки:")
        namber20_iz.setAlignment(Qt.AlignCenter)
        self.layout.addWidget(namber20_iz)

        self.namber20_izz = QLineEdit(self.frame)
        self.namber20_izz.setMinimumWidth(250)
        self.namber20_izz.setAlignment(Qt.AlignCenter)
        if self.data and 'Шифр Катушки' in self.data:
            self.namber20_izz.setText(str(self.data['Шифр Катушки']))
        self.layout.addWidget(self.namber20_izz, alignment=Qt.AlignCenter)

        btn_next = QPushButton("Далее", self.frame)
        btn_next.setMinimumWidth(150)
        btn_next.clicked.connect(self.next_step20)
        self.layout.addWidget(btn_next, alignment=Qt.AlignCenter)

        self.layout.addStretch(1)

    def next_step20(self):
        self.data['Шифр Катушки'] = self.namber20_izz.text()
        # Проверяем, нужно ли открывать Шаг 6 или сразу завершать
        # (В вашем Tkinter коде был переход create_step6, подразумеваем, что он нужен)
        self.create_step21()

    def create_step21(self):
        self.clear_frame_widgets()
        # ... (аналогично для Шага 4: Имя Заказчика) ...
        namber21_iz = QLabel("Введите Заводской номер 2-го ред. уст-ва:")
        namber21_iz.setAlignment(Qt.AlignCenter)
        self.layout.addWidget(namber21_iz)

        self.namber21_izz = QLineEdit(self.frame)
        self.namber21_izz.setMinimumWidth(250)
        self.namber21_izz.setAlignment(Qt.AlignCenter)
        if self.data and 'Заводской номер 2-го ред. уст-ва' in self.data:
            self.namber21_izz.setText(str(self.data['Заводской номер 2-го ред. уст-ва']))
        self.layout.addWidget(self.namber21_izz, alignment=Qt.AlignCenter)

        btn_next = QPushButton("Далее", self.frame)
        btn_next.setMinimumWidth(150)
        btn_next.clicked.connect(self.next_step21)
        self.layout.addWidget(btn_next, alignment=Qt.AlignCenter)

        self.layout.addStretch(1)

    def next_step21(self):
        self.data['Заводской номер 2-го ред. уст-ва'] = self.namber21_izz.text()
        # Проверяем, нужно ли открывать Шаг 6 или сразу завершать
        # (В вашем Tkinter коде был переход create_step6, подразумеваем, что он нужен)
        self.create_step22()

    def create_step22(self):
        self.clear_frame_widgets()
        # ... (аналогично для Шага 4: Имя Заказчика) ...
        namber22_iz = QLabel("Введите Заводской номер 2-го усиливающего уст-ва:")
        namber22_iz.setAlignment(Qt.AlignCenter)
        self.layout.addWidget(namber22_iz)

        self.namber22_izz = QLineEdit(self.frame)
        self.namber22_izz.setMinimumWidth(250)
        self.namber22_izz.setAlignment(Qt.AlignCenter)
        if self.data and 'Заводской номер 2-го усиливающего уст-ва' in self.data:
            self.namber22_izz.setText(str(self.data['Заводской номер 2-го усиливающего уст-ва']))
        self.layout.addWidget(self.namber22_izz, alignment=Qt.AlignCenter)

        btn_next = QPushButton("Далее", self.frame)
        btn_next.setMinimumWidth(150)
        btn_next.clicked.connect(self.next_step22)
        self.layout.addWidget(btn_next, alignment=Qt.AlignCenter)

        self.layout.addStretch(1)

    def next_step22(self):
        self.data['Заводской номер 2-го усиливающего уст-ва'] = self.namber22_izz.text()
        # Проверяем, нужно ли открывать Шаг 6 или сразу завершать
        # (В вашем Tkinter коде был переход create_step6, подразумеваем, что он нужен)
        self.create_step13()

    def create_step13(self):
        self.clear_frame_widgets()
        # ... (аналогично для Шага 4: Имя Заказчика) ...
        namber611_iz = QLabel("Введите Заводской номер Командного Устройства:")
        namber611_iz.setAlignment(Qt.AlignCenter)
        self.layout.addWidget(namber611_iz)

        self.namber611_izz = QLineEdit(self.frame)
        self.namber611_izz.setMinimumWidth(250)
        self.namber611_izz.setAlignment(Qt.AlignCenter)
        if self.data and 'Заводской номер Командного Устройства' in self.data:
            self.namber611_izz.setText(str(self.data['Заводской номер Командного Устройства']))
        self.layout.addWidget(self.namber611_izz, alignment=Qt.AlignCenter)

        btn_next = QPushButton("Далее", self.frame)
        btn_next.setMinimumWidth(150)
        btn_next.clicked.connect(self.next_step13)
        self.layout.addWidget(btn_next, alignment=Qt.AlignCenter)

        self.layout.addStretch(1)

    def next_step13(self):
        self.data['Заводской номер Командного Устройства'] = self.namber611_izz.text()
        # Проверяем, нужно ли открывать Шаг 6 или сразу завершать
        # (В вашем Tkinter коде был переход create_step6, подразумеваем, что он нужен)
        self.create_step14()

    def create_step14(self):
        self.clear_frame_widgets()
        # ... (аналогично для Шага 4: Имя Заказчика) ...
        namber711_iz = QLabel("Введите Заводской номер Фильтра:")
        namber711_iz.setAlignment(Qt.AlignCenter)
        self.layout.addWidget(namber711_iz)

        self.namber711_izz = QLineEdit(self.frame)
        self.namber711_izz.setMinimumWidth(250)
        self.namber711_izz.setAlignment(Qt.AlignCenter)
        if self.data and 'Заводской номер Фильтра' in self.data:
            self.namber711_izz.setText(str(self.data['Заводской номер Фильтра']))
        self.layout.addWidget(self.namber711_izz, alignment=Qt.AlignCenter)

        btn_next = QPushButton("Далее", self.frame)
        btn_next.setMinimumWidth(150)
        btn_next.clicked.connect(self.next_step14)
        self.layout.addWidget(btn_next, alignment=Qt.AlignCenter)

        self.layout.addStretch(1)

    def next_step14(self):
        self.data['Заводской номер Фильтра'] = self.namber711_izz.text()
        # Проверяем, нужно ли открывать Шаг 6 или сразу завершать
        # (В вашем Tkinter коде был переход create_step6, подразумеваем, что он нужен)
        self.create_step4()

    def create_step4(self):
        self.clear_frame_widgets()
        # ... (аналогично для Шага 4: Имя Заказчика) ...
        lbl_name = QLabel("Введите Имя Заказчика:")
        lbl_name.setAlignment(Qt.AlignCenter)
        self.layout.addWidget(lbl_name)

        self.entry_name = QLineEdit(self.frame)
        self.entry_name.setMinimumWidth(250)
        self.entry_name.setAlignment(Qt.AlignCenter)
        if self.data and 'Имя Заказчика' in self.data:
            self.entry_name.setText(str(self.data['Имя Заказчика']))
        self.layout.addWidget(self.entry_name, alignment=Qt.AlignCenter)

        btn_next = QPushButton("Далее", self.frame)
        btn_next.setMinimumWidth(150)
        btn_next.clicked.connect(self.next_step4)
        self.layout.addWidget(btn_next, alignment=Qt.AlignCenter)

        self.layout.addStretch(1)

    def next_step4(self):
        self.data['Имя Заказчика'] = self.entry_name.text()
        # Проверяем, нужно ли открывать Шаг 6 или сразу завершать
        # (В вашем Tkinter коде был переход create_step6, подразумеваем, что он нужен)
        self.create_step111()


    def create_step111(self):
        self.clear_frame_widgets()
        # ... (аналогично для Шага 4: Имя Заказчика) ...
        lbl_name = QLabel("Введите Место Установки:")
        lbl_name.setAlignment(Qt.AlignCenter)
        self.layout.addWidget(lbl_name)

        self.entry_name = QLineEdit(self.frame)
        self.entry_name.setMinimumWidth(250)
        self.entry_name.setAlignment(Qt.AlignCenter)
        if self.data and 'Место Установки' in self.data:
            self.entry_name.setText(str(self.data['Место Установки']))
        self.layout.addWidget(self.entry_name, alignment=Qt.AlignCenter)

        btn_next = QPushButton("Далее", self.frame)
        btn_next.setMinimumWidth(150)
        btn_next.clicked.connect(self.next_step111)
        self.layout.addWidget(btn_next, alignment=Qt.AlignCenter)

        self.layout.addStretch(1)

    def next_step111(self):
        self.data['Место Установки'] = self.entry_name.text()
        # Проверяем, нужно ли открывать Шаг 6 или сразу завершать
        # (В вашем Tkinter коде был переход create_step6, подразумеваем, что он нужен)
        self.create_step6()

    def create_step6(self): # Шаг 6 - Давление
        self.clear_frame_widgets()
        # ... (аналогично для Шага 6: Давление) ...
        lbl_upper_pressure = QLabel("Введите Входное Давление:")
        lbl_upper_pressure.setAlignment(Qt.AlignCenter)
        self.layout.addWidget(lbl_upper_pressure)

        self.entry_upper_pressure = QLineEdit(self.frame)
        self.entry_upper_pressure.setMinimumWidth(250)
        self.entry_upper_pressure.setAlignment(Qt.AlignCenter)
        if self.data and 'Входное Давление' in self.data:
            self.entry_upper_pressure.setText(str(self.data['Входное Давление']))
        self.layout.addWidget(self.entry_upper_pressure, alignment=Qt.AlignCenter)

        lbl_lower_pressure = QLabel("Введите Выходное Давление:")
        lbl_lower_pressure.setAlignment(Qt.AlignCenter)
        self.layout.addWidget(lbl_lower_pressure)

        self.entry_lower_pressure = QLineEdit(self.frame)
        self.entry_lower_pressure.setMinimumWidth(250)
        self.entry_lower_pressure.setAlignment(Qt.AlignCenter)
        if self.data and 'Выходное Давление' in self.data:
            self.entry_lower_pressure.setText(str(self.data['Выходное Давление']))
        self.layout.addWidget(self.entry_lower_pressure, alignment=Qt.AlignCenter)

        btn_finish = QPushButton("Завершить", self.frame)
        btn_finish.setMinimumWidth(150)
        btn_finish.clicked.connect(self.finish_input)
        self.layout.addWidget(btn_finish, alignment=Qt.AlignCenter)

        self.layout.addStretch(1)

    def finish_input(self):
        # Сохраняем параметры
        self.data['Входное Давление'] = self.entry_upper_pressure.text()
        self.data['Выходное Давление'] = self.entry_lower_pressure.text()

        # Обновляем или добавляем профиль
        profile_updated = False
        for i, profile in enumerate(self.saved_profiles):
            # Проверка уникальности по ключевым полям (пример)
            if profile.get('Имя Заказчика') == self.data.get('Имя Заказчика'):
                self.saved_profiles[i] = self.data
                profile_updated = True
                break
        if not profile_updated:
            self.saved_profiles.append(self.data)

        # Сохраняем в файл
        try:
            with open(self.saved_params_file, 'w', encoding='utf-8') as f:
                json.dump(self.saved_profiles, f, ensure_ascii=False, indent=4)
        except IOError as e:
            QMessageBox.warning(self.frame, "Ошибка сохранения", f"Не удалось сохранить параметры: {e}")

        #self.create_word_document()

        # Сохраняем активный профиль
        try:
            with open(ACTIVE_PROFILE_FILE, 'w', encoding='utf-8') as f:
                json.dump(self.data, f, ensure_ascii=False, indent=4)
        except IOError as e:
            QMessageBox.warning(self.frame, "Ошибка сохранения", f"Не удалось сохранить активный профиль: {e}")

        QMessageBox.information(self.frame, "Готово", "Информация заполнена и сохранена.")

        # --- ИСПРАВЛЕНИЯ ЗДЕСЬ ---
        # 1. ИСПУСКАЕМ СИГНАЛ, ЧТОБЫ ЗАПУСТИТЬ MainWindow
        self.data_collected.emit(self.data)
        print("Application logic: Сигнал data_collected эмитирован.")
        self.application_closed.emit()  # Сообщаем, что Application закрывается
        print("Application: Сигнал application_closed эмитирован.")

        self.hide()

    def create_word_document(self):
        try:
            doc = Document()
            current_datetime = datetime.now().strftime("%d.%m.%Y %H:%M:%S")
            doc.add_heading("Информация об испытаниях", level=1)
            doc.add_paragraph(f"Дата создания: {current_datetime}")
            # Добавление основной информации
            for key, value in self.data.items():
                if key not in ['Имя Заказчика', 'Номер протокола']: # Пример фильтрации
                      doc.add_paragraph(f"{key}: {value}")

            # Формирование имени файла
            customer_name = self.data.get('Имя Заказчика', 'Заказчик')
            safe_customer_name = "".join(c for c in customer_name if c.isalnum() or c in (' ', '.', '_')).rstrip()
            filename = f"{safe_customer_name}.docx"
            if not filename or filename == ".docx":
                filename = f"Испытания_{datetime.now().strftime('%Y%m%d_%H%M%S')}.docx"

            doc.save(filename)
            print(f"Документ сохранен как: {filename}")

        except Exception as e:
            QMessageBox.warning(self.frame, "Ошибка Word", f"Не удалось создать Word-документ: {e}")

    def on_close_event(self, event):
        """
        Обработчик события закрытия окна Application (нажатие на крестик).
        """
        print("Application: Обработка события закрытия окна (крестик).")
        # Если мы хотим, чтобы MainWindow остался открытым,
        # мы просто скрываем Application и эмитируем сигнал.
        # Не вызываем app.quit() или event.ignore() и event.accept() напрямую,
        # если MainWindow должен жить.
        self.hide()  # Скрываем UI Application
        self.application_closed.emit()  # Сообщаем, что Application закрывается
        print("Application: UI скрыт, сигнал application_closed эмитирован.")



# Класс для потока генерации чисел
class NumberGeneratorThread(QThread):
    new_number = pyqtSignal(int, int)  # индекс окна, число
    def __init__(self, index):
        super().__init__()
        self.index = index
        self.running = True

    def run(self):
        while self.running:
            num = random.randint(0, 10000)
            self.new_number.emit(self.index, num)
            time.sleep(random.uniform(0.5, 2))

    def stop(self):
        self.running = False

# --- Поток генерации данных ---

class InsertRandomDataThread(QThread):
    def __init__(self):
        super().__init__()
        self._stop_event = threading.Event()

    def run(self):
        while not self._stop_event.is_set():
            value = random.randint(0, 10000)
            value2 = random.randint(0, 10000)
            insert_random_value(value, value2)
            self.msleep(1000)
            client1.close()

    def stop(self):
        self._stop_event.set()


class NumbersWindow(QDialog): # Изменено наследование на QDialog
    closed = pyqtSignal()

    # --- Атрибуты для кнопок ---
    buttons = {} # Словарь для хранения кнопок {idx: button_object}
    # Словарь для хранения соответствия кнопки (idx) и регистра (address, device_id, type)
    BTN_READ_REG = 1
    LAMP_STATUS_1 = 6
    BTN_WRITE_15 = 2
    BTN_WRITE_0 = 4
    BTN_WRITE_2 = 5
    LAMP_STATUS_2 = 3
    BTN_WRITE_REG_D595 = 7
    BTN_WRITE_REG_D597 = 8
    BTN_WRITE_REG_D599 = 9
    BTN_WRITE_REG_D595_0 = 10
    BTN_WRITE_REG_D597_0 = 11
    BTN_WRITE_REG_D599_0 = 12
   # LAMP_STATUS_3 = 1

    # Адреса регистров
    REG_HOLDING_4687 = 4687
    REG_DISCRETE_2092 = 2092
    REG_DISCRETE_2094 = 2094
    REG_WRITE_REG_D599 = 4429
    REG_WRITE_REG_D597 = 4429
    REG_WRITE_REG_D595 = 4429

    # ID устройства
    DEVICE_ID = 5

    # --- Обновленная карта регистров для КЛИКАБЕЛЬНЫХ кнопок ---
    button_register_map = {
        BTN_READ_REG: {'address': REG_HOLDING_4687, 'device_id': DEVICE_ID, 'type': 'read_holding_registers'},
        BTN_WRITE_15: {'address': REG_HOLDING_4687, 'device_id': DEVICE_ID, 'type': 'write_register'},
        BTN_WRITE_0: {'address': REG_HOLDING_4687, 'device_id': DEVICE_ID, 'type': 'write_register'},
        BTN_WRITE_2: {'address': REG_HOLDING_4687, 'device_id': DEVICE_ID, 'type': 'write_register'},
        BTN_WRITE_REG_D595: {'address': REG_WRITE_REG_D595, 'device_id': DEVICE_ID, 'type': 'write_register'},
        BTN_WRITE_REG_D597: {'address': REG_WRITE_REG_D597, 'device_id': DEVICE_ID, 'type': 'write_register'},
        BTN_WRITE_REG_D599: {'address': REG_WRITE_REG_D599, 'device_id': DEVICE_ID, 'type': 'write_register'},
        BTN_WRITE_REG_D595_0: {'address': REG_WRITE_REG_D595, 'device_id': DEVICE_ID, 'type': 'write_register'},
        BTN_WRITE_REG_D597_0: {'address': REG_WRITE_REG_D597, 'device_id': DEVICE_ID, 'type': 'write_register'},
        BTN_WRITE_REG_D599_0: {'address': REG_WRITE_REG_D599, 'device_id': DEVICE_ID, 'type': 'write_register'},
    }

    def __init__(self, parent=None, log_window=None, current_session_id=None, cfg=None):
        super().__init__(parent)
        self.setWindowTitle("Настройка параметров ООО НПП АГРЕГАТ")

        self.log_window = log_window
        self.current_session_id = current_session_id
        self.max_registers = 8
        self.labels = []
        self.buttons = {}  # Словарь для хранения кнопок {idx: button_object}

        self.keys_pressed = set()
        self.active_key_combo = None  # Хранит активную комбинацию (BTN_WRITE_15 или BTN_WRITE_2)

        # --- Стили (без изменений) ---
        self.standard_style = "color: black; font-size: 100px; font-family: Arial; border: 2px solid black; background-color: yellow;"
        self.inactive_style = "color: white; font-size: 100px; font-family: Arial; border: 2px solid black; background-color: gray;"
        self.active_style = "color: black; font-size: 100px; font-family: Arial; border: 4px solid blue; background-color: yellow;"
        self.below_1000_style = "color: white; font-size: 100px; font-family: Arial; border: 2px solid black; background-color: red;"
        self.above_10000_style = "color: white; font-size: 100px; font-family: Arial; border: 2px solid black; background-color: red;"

        # --- Инициализация Modbus (без изменений) ---
        self.mb = ModbusClientSingleton()
        self.current_modbus_config = self.mb.get_config()
        self.connection_error = False
        self.configure_and_connect_modbus(cfg)

        # --- Инициализация UI ---
        self.main_layout = QVBoxLayout()
        self.setLayout(self.main_layout)

        # Верхний ряд с кнопкой "Закрыть"
        top_layout = QHBoxLayout()
        self.btn_close = QPushButton("Закрыть")
        self.btn_close.setFocusPolicy(Qt.NoFocus)
        # Также хорошей практикой будет отключить авто-срабатывание по Enter.
        self.btn_close.setAutoDefault(False)
        self.btn_close.setFixedSize(70, 50)
        self.btn_close.setStyleSheet("background-color: red; color: white; font-weight: bold; font-size: 16px;")
        self.btn_close.clicked.connect(self.close_and_notify)
        top_layout.addStretch()
        top_layout.addWidget(self.btn_close)
        self.main_layout.addLayout(top_layout)

        # --- Layout для кнопок ---
        button_widget = QWidget()
        button_layout = QGridLayout()
        button_widget.setLayout(button_layout)
        button_layout.setRowStretch(0, 1)
        button_layout.setRowStretch(1, 1)
        button_layout.setColumnStretch(0, 1)
        button_layout.setColumnStretch(1, 1)
        button_layout.setColumnStretch(2, 1)
        self.main_layout.addWidget(button_widget)

        # --- Создание кнопок ---
        self.buttons = {}
        for i in range(1, 13):
            btn = self.create_button(f"Кнопка {i}", i)
            self.buttons[i] = btn
            row = (i - 1) // 3
            col = (i - 1) % 3
            button_layout.addWidget(btn, row, col)

        # --- Первоначальная настройка кнопок и лампочек ---
        self.setup_initial_button_states()

        # --- Layout для QLabel (без изменений) ---
        self.grid_layout = QGridLayout()
        self.load_registers_from_file()
        self.init_ui()

        # --- Таймер для опроса QLabel (без изменений) ---
        self.poll_timer = QTimer(self)
        self.poll_timer.timeout.connect(self.poll_modbus)
        self.poll_timer.start(1000)

        # --- НОВЫЕ ТАЙМЕРЫ для опроса лампочек ---
        self.lamp_poll_timer1 = QTimer(self)
        self.lamp_poll_timer1.timeout.connect(lambda: self.poll_lamp_status(self.LAMP_STATUS_1, self.REG_DISCRETE_2092))

        self.lamp_poll_timer2 = QTimer(self)
        self.lamp_poll_timer2.timeout.connect(lambda: self.poll_lamp_status(self.LAMP_STATUS_2, self.REG_DISCRETE_2094))

        # self.lamp_poll_timer3 = QTimer(self)
        # self.lamp_poll_timer3.timeout.connect(lambda: self.poll_lamp_status(self.LAMP_STATUS_3, self.REG_HOLDING_4687))

        self.start_lamp_timers()

        self.set_active_number(0)  # Пример установки активного QLabel

    # --- Методы для создания и управления кнопками ---
    def keyPressEvent(self, event):
        """Перехватывает нажатия клавиш на уровне окна."""
        if event.isAutoRepeat() or self.active_key_combo is not None:
            # Игнорировать автоповтор и новые нажатия, пока активна комбинация
            super().keyPressEvent(event)
            return

        self.keys_pressed.add(event.key())

        # Проверка комбинации "Стрелка Вниз + Пробел"
        if Qt.Key_Down in self.keys_pressed:
            print("Обнаружена комбинация: Стрелка Вниз + Пробел")
            self.active_key_combo = self.BTN_WRITE_15
            self.button_clicked(self.BTN_WRITE_15)  # Имитируем нажатие кнопки 3

        # Проверка комбинации "Стрелка Вверх + Пробел"
        elif Qt.Key_Up in self.keys_pressed:
            print("Обнаружена комбинация: Стрелка Вверх + Пробел")
            self.active_key_combo = self.BTN_WRITE_2
            self.button_clicked(self.BTN_WRITE_2)  # Имитируем нажатие кнопки 5

        super().keyPressEvent(event)

    def keyReleaseEvent(self, event):
        """Перехватывает отпускание клавиш."""
        if event.isAutoRepeat():
            super().keyReleaseEvent(event)
            return

        released_key = event.key()

        # Проверяем, была ли отпущенная клавиша частью активной комбинации
        combo_was_active = False
        if self.active_key_combo == self.BTN_WRITE_15 and (released_key == Qt.Key_Down or released_key == Qt.Key_Space):
            combo_was_active = True
        elif self.active_key_combo == self.BTN_WRITE_2 and (released_key == Qt.Key_Up or released_key == Qt.Key_Space):
            combo_was_active = True

        if combo_was_active:
            print(f"Комбинация ({self.active_key_combo}) отпущена. Отправка '0'.")
            self.button_clicked(self.BTN_WRITE_0)  # Записываем '0' при отпускании
            self.active_key_combo = None  # Сбрасываем флаг

        if released_key in self.keys_pressed:
            self.keys_pressed.remove(released_key)

        super().keyReleaseEvent(event)

    # --- Остальные методы класса (с небольшими изменениями в setup_initial_button_states и button_clicked) ---
    def create_button(self, text, idx):
        btn = QPushButton(text)
        btn.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)

        btn.setFocusPolicy(Qt.NoFocus)

        if idx not in [self.LAMP_STATUS_1, self.LAMP_STATUS_2]:
            btn.clicked.connect(lambda checked, button_idx=idx: self.button_clicked(button_idx))
        font = QFont("Arial", 16)
        btn.setFont(font)
        return btn

    def setup_initial_button_states(self):
        """Задает начальные тексты и состояния для кнопок и лампочек."""
        self.buttons[self.BTN_READ_REG].setText(f"Читать\n{self.REG_HOLDING_4687}")
        self.buttons[self.BTN_WRITE_15].setText(f"Записать '22214115'\nв {self.REG_HOLDING_4687}\n(Вниз + Пробел)")
        self.buttons[self.BTN_WRITE_0].setText(f"Записать '0'\nв {self.REG_HOLDING_4687}")
        self.buttons[self.BTN_WRITE_2].setText(f"Записать '2'\nв {self.REG_HOLDING_4687}\n(Вверх + Пробел)")

        self.update_lamp_state(self.LAMP_STATUS_1, False, "Ожидание...")
        self.buttons[self.LAMP_STATUS_1].setEnabled(False)

        self.update_lamp_state(self.LAMP_STATUS_2, False, "Ожидание...")
        self.buttons[self.LAMP_STATUS_2].setEnabled(False)

        self.buttons[self.BTN_WRITE_REG_D595].setText(f'ОТКРЫТЬ ВХОД')
        self.buttons[self.BTN_WRITE_REG_D597].setText(f'ОТКРЫТЬ ВЫХОД')
        self.buttons[self.BTN_WRITE_REG_D599].setText(f'ВКЛ ТУПИК')

        self.buttons[self.BTN_WRITE_REG_D595_0].setText(f'ЗАКРЫТЬ ВХОД')
        self.buttons[self.BTN_WRITE_REG_D597_0].setText(f'ЗАКРЫТЬ ВЫХОД')
        self.buttons[self.BTN_WRITE_REG_D599_0].setText(f'ВЫКЛ ТУПИК')

    def button_clicked(self, idx):
        """Обработчик нажатия для кнопок (прямого и имитированного)."""
        print(f"Действие для кнопки {idx} вызвано.")

        if self.connection_error or not self.mb.is_connected():
            print("Modbus не подключен.")
            self.update_button_text(idx, "Нет связи!")
            QTimer.singleShot(2000, self.setup_initial_button_states)
            return

        button_info = self.button_register_map.get(idx)
        current_button = self.buttons[idx]

        try:
            if idx == self.BTN_READ_REG:
                address = button_info['address']
                current_button.setText("Чтение...")
                result = self.mb.read_holding_registers(address=address, count=1, device_id=self.DEVICE_ID)
                if result is not None:
                    self.update_button_text(idx, f"Значение:\n{result}")
                else:
                    self.update_button_text(idx, "Ошибка чтения")

            elif idx == self.BTN_WRITE_15:
                # Этот блок теперь выполняется и при нажатии кнопки 3, и при комбинации Вниз+Пробел
                self._perform_write(idx, 25, button_info, current_button)

            elif idx == self.BTN_WRITE_0:
                # Выполняется при нажатии кнопки 4 и при отпускании комбинаций
                self._perform_write(idx, 0, button_info, current_button)

            elif idx == self.BTN_WRITE_2:
                # Этот блок теперь выполняется и при нажатии кнопки 5, и при комбинации Вверх+Пробел
                self._perform_write(idx, 2, button_info, current_button)
                # Данный блок кода управляет кнопками давления.
            elif idx == self.BTN_WRITE_REG_D595:
                self._perform_write(idx, 10, button_info, current_button)
                time.sleep(2)
                self._perform_write(idx, 0, button_info, current_button)

            elif idx == self.BTN_WRITE_REG_D597:
                self._perform_write(idx, 12, button_info, current_button)
                time.sleep(2)
                self._perform_write(idx, 0, button_info, current_button)

            elif idx == self.BTN_WRITE_REG_D599:
                self._perform_write(idx, 13, button_info, current_button)

            elif idx == self.BTN_WRITE_REG_D595_0:
                self._perform_write(idx, 11, button_info, current_button)
                time.sleep(2)
                self._perform_write(idx, 0, button_info, current_button)

            elif idx == self.BTN_WRITE_REG_D597_0:
                self._perform_write(idx, 13, button_info, current_button)
                time.sleep(2)
                self._perform_write(idx, 0, button_info, current_button)

            elif idx == self.BTN_WRITE_REG_D599_0:
                self._perform_write(idx, 12, button_info, current_button)
                time.sleep(10)
                self._perform_write(idx, 0, button_info, current_button)

        except Exception as e:
            print(f"Критическая ошибка при обработке кнопки {idx}: {e}")
            self.update_button_text(idx, "Критич. ошибка")

        # Восстанавливаем текст кнопок через 2 сек, если это не действие отпускания клавиш
        is_key_release_action = (idx == self.BTN_WRITE_0 and self.active_key_combo is not None)
        if not is_key_release_action:
            QTimer.singleShot(2000, self.setup_initial_button_states)

    def _perform_write(self, idx, value, button_info, current_button):
        """Вспомогательный метод для выполнения записи в регистр."""
        address = button_info['address']
        current_button.setText("Запись...")
        result = self.mb.write_register(address=address, value=value, device_id=self.DEVICE_ID)
        if result:
            self.update_button_text(idx, "Запись ОК")
            print(f"Успешно записано {value} в регистр {address}")
        else:
            self.update_button_text(idx, "Ошибка записи")

    def update_button_text(self, idx, new_text):
        if idx in self.buttons: self.buttons[idx].setText(new_text)

    def update_lamp_state(self, lamp_idx, is_active, status_text):
        if lamp_idx not in self.buttons: return
        lamp = self.buttons[lamp_idx]
        reg_text = self.REG_DISCRETE_2092 if lamp_idx == self.LAMP_STATUS_1 else self.REG_DISCRETE_2094
        lamp.setText(f"{status_text}\n(Рег. {reg_text})")

        if "Нет связи" in status_text or "Ошибка" in status_text:
            color = "orange"
        elif is_active:
            color = "lightgreen"
        else:
            color = "lightgray"
        lamp.setStyleSheet(f"background-color: {color}; font-size: 16px;")

    def start_lamp_timers(self):
        print("Запуск таймеров для лампочек...")
        self.lamp_poll_timer1.start(1200)
        self.lamp_poll_timer2.start(1500)

    def stop_all_timers(self):
        print("Остановка всех таймеров...")
        self.poll_timer.stop()
        self.lamp_poll_timer1.stop()
        self.lamp_poll_timer2.stop()

    def poll_lamp_status(self, lamp_idx, address):
        if self.connection_error or not self.mb.is_connected():
            self.update_lamp_state(lamp_idx, False, "Нет связи")
            return
        try:
            result = self.mb.read_discrete_inputs(address=address, count=1, device_id=self.DEVICE_ID)
            if result and isinstance(result, list) and len(result) > 0:
                self.update_lamp_state(lamp_idx, result[0], "ON" if result[0] else "OFF")
            else:
                self.update_lamp_state(lamp_idx, False, "Ошибка чтения")
        except Exception as e:
            self.update_lamp_state(lamp_idx, False, "Критич. ошибка")

    # --- Методы для QLabel (отображение данных регистров) ---
    def load_registers_from_file(self):
        """Загружает конфигурацию регистров из REGISTERS_FILE.
        Заполняет self.registers_data и self.modbus_addresses для всех найденных регистров.
        Определяет фактическое количество регистров для отображения (не более self.max_registers)."""

        self.registers_data = {} # Очищаем предыдущие данные
        self.modbus_addresses = {} # Очищаем предыдущие адреса
        self.num_display_registers = 0 # Счетчик отображаемых регистров

        if not os.path.exists(REGISTERS_FILE):
            error_msg = f"File {REGISTERS_FILE} not found. Using empty configuration."
            print(error_msg)
            if self.log_window:
                self.log_window.log_message(error_msg, context="NumbersWindow", session_key=self.current_session_id)
            return

        try:
            with open(REGISTERS_FILE, 'r', encoding='utf-8') as f:
                data = json.load(f)
                if not isinstance(data, dict):
                    error_msg = f"Invalid data format in {REGISTERS_FILE}. Expected a dictionary."
                    print(error_msg)
                    if self.log_window:
                        self.log_window.log_message(error_msg, context="NumbersWindow", session_key=self.current_session_id)
                    return

                # Сортируем ключи, чтобы обрабатывать регистры в порядке следования (slot 0, 1, 2...)
                sorted_keys = sorted([k for k in data.keys() if k.isdigit()], key=int)

                # Определяем, сколько регистров реально нужно отобразить (до self.max_registers)
                for i in range(self.max_registers):
                    slot_index_str = str(i)
                    if slot_index_str in data:
                        entry = data[slot_index_str]
                        # Проверяем, что запись является словарем и содержит 'address'
                        if isinstance(entry, dict) and 'address' in entry and entry['address'] not in [None, ""]:
                            self.registers_data[slot_index_str] = entry # Сохраняем всю информацию о регистре
                            self.modbus_addresses[slot_index_str] = entry['address'] # Сохраняем только адрес Modbus
                            self.num_display_registers += 1 # Увеличиваем счетчик отображаемых регистров
                        else:
                            # Логируем, если запись некорректна, но продолжаем, т.к. это не критично
                            warning_msg = f"Skipping invalid entry for slot {slot_index_str} in {REGISTERS_FILE}: Missing or empty 'address'."
                            print(f"Warning: {warning_msg}")
                            if self.log_window:
                                self.log_window.log_message(warning_msg, context="NumbersWindow", session_key=self.current_session_id)
                    else:
                        # Если ключ отсутствует, значит, этот слот не используется. Позднее нужно будет удалить данный фрагмент кода
                        pass

                print(f"Loaded {len(self.registers_data)} register configurations.")
                print(f"Preparing to display {self.num_display_registers} widgets.")
                if self.log_window:
                    self.log_window.log_message(f"Loaded {len(self.registers_data)} register configurations.", context="NumbersWindow", session_key=self.current_session_id)
                    self.log_window.log_message(f"Modbus addresses mapping (slot_index -> modbus_address): {self.modbus_addresses}", context="NumbersWindow", session_key=self.current_session_id)

        except (json.JSONDecodeError, IOError, TypeError) as e:
            error_msg = f"Error loading {REGISTERS_FILE}: {e}"
            print(f"Error: {error_msg}")
            if self.log_window:
                self.log_window.log_message(error_msg, context="NumbersWindow", session_key=self.current_session_id)
            # Сбрасываем все, чтобы избежать ошибок в дальнейшем
            self.registers_data = {}
            self.modbus_addresses = {}
            self.num_display_registers = 0


    def init_ui(self):
        """Инициализирует UI, создавая QLabel виджеты для отображения значений регистров."""

        # --- Очистка старых виджетовQLabel ---
        # Удаляем все виджеты из grid_layout
        while self.grid_layout.count():
            item = self.grid_layout.takeAt(0)
            widget = item.widget()
            if widget:
                widget.deleteLater() # Планируем удаление виджета

        self.labels.clear() # Очищаем список самих виджетов QLabel

        # --- Создание новых виджетов ---
        # Количество создаваемых виджетов определяется self.num_display_registers
        for i in range(self.num_display_registers):
            row = i // 2 # Размещаем в 2 столбца
            col = i % 2

            slot_index_str = str(i)
            # Мы создаем виджет только если регистр настроен (т.е. i < self.num_display_registers)
            register_info = self.registers_data[slot_index_str]

            # Создаем вертикальный layout для каждого регистра (заголовок + значение)
            v_layout = QVBoxLayout()
            label_title = QLabel(register_info.get('name', f'Регистр {slot_index_str}'))
            label_value = QLabel("0") # Начальное значение

            # --- Настройки заголовка ---
            label_title.setFixedSize(350, 50)
            label_title.setAlignment(Qt.AlignCenter)
            label_title.setStyleSheet("font-size: 24px; font-weight: bold; color: black;") # Стиль заголовка
            label_title.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)

            # --- Настройки значения ---
            label_value.setMinimumSize(350, 160)
            label_value.setAlignment(Qt.AlignCenter)
            label_value.setStyleSheet(self.standard_style) # Применяем стиль по умолчанию
            label_value.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Ignored) # Растягиваем по ширине, высота игнорируется

            # Добавляем виджеты в вертикальный layout
            v_layout.addWidget(label_title)
            v_layout.addWidget(label_value)

            # Создаем контейнер-виджет для этого вертикального layout
            container_widget = QWidget()
            container_widget.setLayout(v_layout)

            # Добавляем контейнер в сетку grid_layout
            self.grid_layout.addWidget(container_widget, row, col)

            # Добавляем сам QLabel значения в список self.labels для доступа
            self.labels.append(label_value)

        # Размещаем grid_layout в основном layout
        self.main_layout.addLayout(self.grid_layout)
        self.main_layout.addStretch() # Добавляем растяжение, чтобы контент был вверху

        self.setLayout(self.main_layout) # Устанавливаем главный layout

        print(f"UI initialized with {len(self.labels)} label widgets.")
        if self.log_window:
            self.log_window.log_message(f"UI initialized with {len(self.labels)} label widgets.", context="NumbersWindow", session_key=self.current_session_id)


    def update_number(self, index, value, is_active_slot):
        """Обновляет значение в QLabel и применяет соответствующий стиль.
        index: индекс метки (0, 1, ...).
        value: значение для отображения (может быть числом или строкой ошибки).
        is_active_slot: True, если для этого слота есть настроенный адрес Modbus в registers_data.
        """
        # Проверяем, существует ли метка с таким индексом
        if 0 <= index < len(self.labels):
            label = self.labels[index]
            label.setText(str(value)) # Обновляем текст

            slot_index_str = str(index)
            # Проверяем, настроен ли этот слот (есть ли запись в registers_data)
            is_configured_slot = slot_index_str in self.registers_data

            current_style = ""

            # Определяем стиль на основе активности и значения
            if not is_configured_slot or not is_active_slot:
                # Если слот не настроен или Modbus НЕ подключен/ошибка чтения
                current_style = self.inactive_style
                # Если слот настроен, но неактивен (например, нет связи), показываем сообщение
                if is_configured_slot and not is_active_slot:
                    label.setText("Нет связи") # Или "Ошибка"
            else:
                # Слот настроен и активен (Modbus подключен)
                try:
                    numeric_value = float(value) # Пытаемся преобразовать в число
                    # Применяем условное форматирование на основе значения
                    if numeric_value < 0:
                        current_style = self.below_1000_style
                    elif numeric_value > 10000:
                        current_style = self.above_10000_style
                    else:
                        current_style = self.standard_style
                except (ValueError, TypeError):
                    # Если значение не является числом (например, "OK", "Ошибка чтения")
                    current_style = self.standard_style # Используем стандартный стиль для таких случаев
                    # Если это сообщение об ошибке, возможно, стоит использовать другой стиль
                    if "Ошибка" in str(value):
                         current_style = self.inactive_style # Или отдельный стиль для ошибок

            # Применяем финальный стиль
            label.setStyleSheet(current_style)

        else:
            # Если индекс выходит за пределы, логируем предупреждение
            warning_msg = f"Index {index} out of range for labels (count: {len(self.labels)})."
            print(f"Warning: {warning_msg}")
            if self.log_window:
                self.log_window.log_message(warning_msg, context="NumbersWindow", session_key=self.current_session_id)


    def set_active_number(self, index_to_activate):
        """Устанавливает стиль для активного QLabel и сбрасывает остальные."""
        # Убедимся, что у нас достаточно меток (это должно гарантироваться init_ui)
        if not self.labels:
            self.log_window.log_message("Error: No labels available in set_active_number.", context="NumbersWindow",
                                        session_key=self.current_session_id)
            return

        # Перебираем только те слоты, для которых есть виджеты
        for i in range(len(self.labels)):  # Используем len(self.labels) вместо self.num_display_registers
            label = self.labels[i]
            slot_index_str = str(i)

            # Определяем, настроен ли этот слот (есть ли запись в registers_data)
            is_configured_slot = slot_index_str in self.registers_data
            # Слот считается активным, если он настроен
            is_active_slot = is_configured_slot

            # Получаем текущее значение из label для условного форматирования
            current_value_text = label.text()
            current_value_numeric = None
            try:
                current_value_numeric = float(current_value_text)
            except (ValueError, TypeError):
                pass

            # Определяем базовый стиль
            base_style = self.inactive_style  # По умолчанию неактивный стиль
            if is_configured_slot:
                if current_value_numeric is not None:
                    # Применяем условное форматирование
                    if current_value_numeric < 0:
                        base_style = self.below_1000_style
                    elif current_value_numeric > 10000:
                        base_style = self.above_10000_style
                    else:
                        base_style = self.standard_style
                else:
                    base_style = self.standard_style  # Стандартный, если не числовое

            # Применяем стиль
            if i == index_to_activate and is_configured_slot:  # Активный слот, который должен быть подсвечен
                label.setStyleSheet(self.active_style)
            else:  # Неактивный слот или не целевой
                label.setStyleSheet(base_style)

    def set_connection_parameters(self, cfg):
        self.mb.disconnect()
        self.mb.configure(**cfg)
        self.mb.connect()

    def poll_modbus(self):
        """
        Опрашивает Modbus, читает регистры, применяет коэффициенты и обновляет UI.
        """
        # Получаем клиент Modbus
        DEFAULT_DEVICE_ID = 5

        if not self.mb.is_connected():
            self.mb.configure(**self.current_modbus_config)  # Используем загруженную конфиг
            self.mb.connect()

        device_id = self.mb.get_config().get('device_id', DEFAULT_DEVICE_ID)

        read_values = []  # Предполагаем, что self.mb уже инициализирован и подключен

        # Если клиент не подключен, показываем тире и неактивный стиль для всех слотов
        if not self.mb or not self.mb.is_connected():
            # Обновляем все 8 слотов (потенциальных)
            for i in range(self.max_registers):  # Проходим до max_registers (8)
                slot_index = str(i)
                # Проверяем, есть ли для этого слота назначенный адрес Modbus
                is_active_slot = slot_index in self.modbus_addresses and self.modbus_addresses[slot_index] is not None
                self.update_number(i, "-", is_active_slot=is_active_slot)  # Показываем тире
            #self.status_label.setText("Статус: Modbus не подключен!")  # Обновляем статус
            return

        #self.status_label.setText("Статус: Подключено. Опрос...")  # Обновляем статус во время опроса

        # Получаем конфигурацию Modbus (например, device_id)
        cfg = self.mb.get_config()  # Пример: self.current_modbus_config
        device_id = cfg.get('device_id', 5)  # Получаем device_id из конфигурации, по умолчанию 1

        # Словарь для хранения прочитанных и преобразованных значений {slot_index: value}
        processed_values = {}
        # Список для отслеживания, какие слоты были успешно прочитаны
        successfully_read_slots = []

        # Проходим по всем регистрам, которые были настроены
        for slot_index_str, modbus_addr in self.modbus_addresses.items():
            # Преобразуем индекс слота в int для использования с self.labels и update_number
            try:
                slot_index_int = int(slot_index_str)
            except ValueError:
                self.log_message(f"Invalid slot index '{slot_index_str}' in modbus_addresses.", context="NumbersWindow")
                continue  # Пропускаем этот недопустимый индекс

            # Проверяем, есть ли адрес для этого слота (т.е. активен ли он)
            is_active_slot = modbus_addr is not None
            if is_active_slot:
                try:
                    registers = self.mb.read_holding_registers(address=modbus_addr, count=1, device_id=device_id)
                    if registers is not None:
                        # Если это объект результата, а не список значений:
                        if hasattr(registers, 'isError'):
                            self.log_message(
                                f"Modbus read error for slot {slot_index_int}, address {modbus_addr}. Error code: {getattr(registers, 'error_code', 'N/A')}",
                                context="NumbersWindow", session_key=self.current_session_id)
                            processed_values[slot_index_int] = "-"
                            continue  # Переходим к следующему слоту

                        # Если это действительно список значений:
                        raw_value = registers
                        # --- Преобразование в int ---
                        try:
                            processed_value = int(raw_value[0])
                        except (ValueError, TypeError):
                            self.log_window.log_message(
                                f"Warning: Could not convert value '{raw_value}' to int for slot {slot_index_int}, address {modbus_addr}.",
                                context="NumbersWindow",
                                session_key=self.current_session_id)
                            processed_value = 0  # Значение по умолчанию при ошибке преобразования

                        successfully_read_slots.append(slot_index_int)  # Добавляем индекс слота в список успешно прочитанных

                        # --- Применение коэффициентов и расчеты ---
                        # Получаем данные регистра (включая коэффициенты)
                        register_info = self.registers_data.get(slot_index_str)

                        if register_info and 'coeffs' in register_info:
                            coeffs = register_info['coeffs']
                            # Получаем значения коэффициентов, используя '' как значение по умолчанию
                            general_coeff = float(
                                coeffs.get('general_coeff', '0') or '0')  # Используем '0' если пусто или None
                            sensor_coeff = float(coeffs.get('sensor_coeff', '0') or '0')
                            negative_coeff = float(coeffs.get('negative_coeff', '0') or '0')

                            # final_value = 0  # Значение для отображения
                            if slot_index_str == '0':  # Первый регистр (Normal 1)
                                D1 = processed_value
                                D2 = D1 - general_coeff  # Используем general_coeff вместо 800
                                regD542_val = sensor_coeff  # Используем sensor_coeff вместо 1000
                                D3 = regD542_val * 10000  # Стационарное умножение
                                D4 = D3 / (negative_coeff or 3200)  # Используем negative_coeff, делим на 3200 если 0
                                D5 = D2 * D4
                                D6 = D5 / 10000  # Стационарное деление
                                division_val = 10.0
                                if division_val == 0: division_val = 1  # Избегаем деления на ноль
                                final_value = round(D6 / division_val + 0.2, 3)

                            elif slot_index_str == '1':  # Второй регистр (Normal 2)
                                D1 = processed_value
                                D2 = D1 - general_coeff  # Используем general_coeff вместо 200
                                regD538_val = sensor_coeff
                                D3 = regD538_val * 10000
                                D4 = D3 / (negative_coeff or 800)  # Используем negative_coeff, делим на 800 если 0
                                D5 = D2 * D4
                                D6 = D5 / 10000
                                division_val = 10.0
                                if division_val == 0: division_val = 1
                                final_value = round(D6 / division_val, 3)

                            elif slot_index_str == '2':  # Третий регистр (Normal 3)
                                D1 = processed_value
                                D2 = D1 - general_coeff  # Используем general_coeff вместо 200
                                regD540_val = sensor_coeff
                                D3 = regD540_val * 10000
                                D4 = D3 / (negative_coeff or 800)
                                D5 = D2 * D4
                                D6 = D5 / 10000
                                division_val = 10.0
                                if division_val == 0: division_val = 1
                                final_value = round(D6 / division_val, 3)

                            elif slot_index_str == '3':  # Четвертый регистр (Normal 4)
                                D1 = processed_value
                                D2 = D1 - general_coeff  # Используем general_coeff вместо 800
                                regD542_val = sensor_coeff
                                D3 = regD542_val * 10000
                                D4 = D3 / (negative_coeff or 3200)  # Используем negative_coeff, делим на 3200 если 0
                                D5 = D2 * D4
                                D6 = D5 / 10000
                                division_val = 10.0
                                if division_val == 0: division_val = 1
                                final_value = round(D6 / division_val, 3)


                            elif slot_index_str == '4':  # Четвертый регистр (Normal 5)

                                D1 = processed_value

                                D2 = D1 - general_coeff  # Используем general_coeff вместо 800

                                regD542_val = sensor_coeff

                                D3 = regD542_val * 10000

                                D4 = D3 / (negative_coeff or 3200)  # Используем negative_coeff, делим на 3200 если 0

                                D5 = D2 * D4

                                D6 = D5 / 10000

                                division_val = 10.0

                                if division_val == 0: division_val = 1

                                final_value = round(D6 / division_val, 3)

                            elif slot_index_str == '5':  # Четвертый регистр (Normal 6)
                                D1 = processed_value
                                D2 = D1 - general_coeff  # Используем general_coeff вместо 800
                                regD542_val = sensor_coeff
                                D3 = regD542_val * 10000
                                D4 = D3 / (negative_coeff or 3200)  # Используем negative_coeff, делим на 3200 если 0
                                D5 = D2 * D4
                                D6 = D5 / 10000
                                division_val = 10.0
                                if division_val == 0: division_val = 1
                                final_value = round(D6 / division_val, 3)

                            elif slot_index_str == '6':  # Четвертый регистр (Normal 7)
                                D1 = processed_value
                                D2 = D1 - general_coeff  # Используем general_coeff вместо 800
                                regD542_val = sensor_coeff
                                D3 = regD542_val * 10000
                                D4 = D3 / (negative_coeff or 3200)  # Используем negative_coeff, делим на 3200 если 0
                                D5 = D2 * D4
                                D6 = D5 / 10000
                                division_val = 10.0
                                if division_val == 0: division_val = 1
                                final_value = round(D6 / division_val, 3)

                            elif slot_index_str == '7':  # Четвертый регистр (Normal 8)
                                D1 = processed_value
                                D2 = D1 - general_coeff  # Используем general_coeff вместо 800
                                regD542_val = sensor_coeff
                                D3 = regD542_val * 10000
                                D4 = D3 / (negative_coeff or 3200)  # Используем negative_coeff, делим на 3200 если 0
                                D5 = D2 * D4
                                D6 = D5 / 10000
                                division_val = 10.0
                                if division_val == 0: division_val = 1
                                final_value = round(D6 / division_val, 3)

                            # Сохраняем результат для отображения
                            processed_values[slot_index_int] = final_value

                        else:  # Если для регистра нет данных или коэффициентов
                            self.log_window.log_message \
                                (f"No register data or coefficients found for slot {slot_index_int}, address {modbus_addr}.",
                                 context="NumbersWindow")
                            processed_values[slot_index_int] = "-"  # Показываем тире
                    else:  # Ошибка чтения Modbus или нет данных
                        self.log_window.log_message(
                            f"Modbus read failed or returned error for slot {slot_index_int}, address {modbus_addr}",
                            context="NumbersWindow",
                            session_key=self.current_session_id)
                        processed_values[slot_index_int] = "-"  # Показываем тире
                except Exception as e:  # Ловим другие возможные ошибки (например, в `read_holding_registers`)
                    self.log_window.log_message(
                        f"Error during Modbus read/processing for slot {slot_index_int}, address {modbus_addr}: {e}",
                        context="NumbersWindow",
                        session_key=self.current_session_id)
                    processed_values[slot_index_int] = "-"  # Показываем тире
            else:  # Если слот не активен (нет адреса)
                processed_values[slot_index_int] = "-"  # Показываем тире

        # --- Обновляем все QLabel ---
        # Сначала сбрасываем стиль всех слотов, если они не были успешно прочитаны
        # или если для них нет активного адреса
        num_labels_to_update = len(self.labels)
        print(f"DEBUG: Updating UI. Number of labels to update: {num_labels_to_update}")

        for i in range(num_labels_to_update):  # <-- ИЗМЕНЕНИЕ ЗДЕСЬ
            # Теперь i будет гарантированно в диапазоне от 0 до num_labels_to_update - 1
            label_to_update = self.labels[i]
            value_to_display = processed_values.get(i, "-")

            is_active_slot = str(i) in self.modbus_addresses and self.modbus_addresses[str(i)] is not None

            # Проверяем, был ли слот успешно прочитан
            # Важно: 'i' здесь - это int, а в successfully_read_slots тоже int
            was_read_successfully = i in successfully_read_slots

            if not was_read_successfully and not is_active_slot:
                value_to_display = "-"
                is_active_slot = False

            self.update_number(i, value_to_display, is_active_slot=is_active_slot)

        # --- Устанавливаем стиль активного окна ---
        first_active_index = -1
        if successfully_read_slots:
            # Убедимся, что первый активный индекс также находится в пределах существующих меток
            # Хотя, если successfully_read_slots формируется из modbus_addresses, это должно быть так.
            potential_first_active = successfully_read_slots[0]
            if 0 <= potential_first_active < num_labels_to_update:
                first_active_index = potential_first_active
            else:
                # Если первый успешно прочитанный слот выходит за пределы отображаемых,
                # ищем первый подходящий.
                for idx in successfully_read_slots:
                    if 0 <= idx < num_labels_to_update:
                        first_active_index = idx
                        break

        # Если first_active_index все еще -1, но есть активные слоты,
        # можно попробовать найти первый активный слот (даже если он не был прочитан)
        if first_active_index == -1:
            for i in range(num_labels_to_update):
                slot_index_str = str(i)
                if slot_index_str in self.modbus_addresses and self.modbus_addresses[slot_index_str] is not None:
                    first_active_index = i
                    break

        self.set_active_number(first_active_index)

    def configure_and_connect_modbus(self, cfg):
        if not cfg:
            print("Конфигурация Modbus не предоставлена.")
            self.connection_error = True
            return
        try:
            self.mb.configure(**cfg)
            print("Modbus client configured.")
            if self.log_window: self.log_window.log_message("Modbus client configured.", context="NumbersWindow",
                                                            session_key=self.current_session_id)

            if not self.mb.connect():
                print("Warning: Failed to connect to Modbus on initialization.")
                if self.log_window: self.log_window.log_message("Warning: Failed to connect to Modbus.",
                                                                context="NumbersWindow",
                                                                session_key=self.current_session_id)
                self.connection_error = True
            else:
                print("Modbus client connected successfully.")
                if self.log_window: self.log_window.log_message("Modbus client connected.", context="NumbersWindow",
                                                                session_key=self.current_session_id)

        except Exception as e:
            print(f"Error configuring/connecting Modbus client: {e}")
            if self.log_window: self.log_window.log_message(f"Error configuring Modbus: {e}", context="NumbersWindow",
                                                            session_key=self.current_session_id)
            self.connection_error = True


    def close_and_notify(self):
        """Обработчик нажатия кнопки 'Закрыть'."""
        print("Closing NumbersWindow...")
        self.poll_timer.stop()
        self.mb.disconnect() # Отключаемся от Modbus
        self.closed.emit()
        self.close()


    def closeEvent(self, event):
        """Перехватываем событие закрытия окна."""
        self.log_window.log_message(
            f"Закрыто окно с постоянным чтением регистров NumberWindow",
            context="NumbersWindow",
            session_key=self.current_session_id)
        self.stop_all_timers()
        self.close_and_notify()
        event.accept()


class PasswordDialog(QDialog):
    def __init__(self, parent=None, prompt="Введите пароль для подтверждения"):
        super().__init__(parent)
        self.password = None
        self.setWindowTitle("Подтверждение пароля")
        self._setup_ui(prompt)

    def _setup_ui(self, prompt):
        layout = QVBoxLayout(self)
        form = QFormLayout()
        self.pwd_edit = QLineEdit()
        self.pwd_edit.setEchoMode(QLineEdit.Password)
        form.addRow(QLabel(prompt), self.pwd_edit)
        layout.addLayout(form)

        buttons = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        buttons.accepted.connect(self._accept)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)

    def _accept(self):
        self.password = self.pwd_edit.text()
        self.accept()


class TimerWindow(QWidget):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Таймер")
        self.setFixedSize(350, 200)

        self.layout = QVBoxLayout()

        self.time_label = QLabel("00:00:00")
        self.time_label.setStyleSheet("font-size: 48pt; font-weight: bold;")
        self.time_label.setAlignment(Qt.AlignCenter)
        self.layout.addWidget(self.time_label)

        self.start_stop_btn = QPushButton("Старт")
        self.reset_btn = QPushButton("Сброс")
        self.layout.addWidget(self.start_stop_btn)
        self.layout.addWidget(self.reset_btn)

        self.setLayout(self.layout)

        self.timer = QTimer()
        self.timer.timeout.connect(self.update_time)
        self.seconds = 0
        self.running = False

        # Связи кнопок
        self.start_stop_btn.clicked.connect(self.toggle_timer)
        self.reset_btn.clicked.connect(self.reset_timer)

    def toggle_timer(self):
        if not self.running:
            self.timer.start(1000)
            self.start_stop_btn.setText("Стоп")
            self.running = True
        else:
            self.timer.stop()
            self.start_stop_btn.setText("Старт")
            self.running = False

    def reset_timer(self):
        self.timer.stop()
        self.seconds = 0
        self.time_label.setText("00:00:00")
        self.start_stop_btn.setText("Старт")
        self.running = False

    def update_time(self):
        self.seconds += 1
        hrs = self.seconds // 3600
        mins = (self.seconds % 3600) // 60
        secs = self.seconds % 60
        self.time_label.setText(f"{hrs:02d}:{mins:02d}:{secs:02d}")


contentess = 0
contentess1 = 0

class SecondModbusWindow(QWidget):
    closed = pyqtSignal()

    def __init__(self):
        super().__init__()
        self.setWindowTitle("Обращение к TP04P")
        self.resize(700, 450)

        self.layout = QVBoxLayout()
        self.mb = ModbusClientSingleton()

        self.label_press = QLabel("Заданное ДАВЛЕНИЕ")
        self.label_exit = QLabel("ВЫХОДНОЕ ДАВЛЕНИЕ")
        for label in [self.label_press, self.label_exit]:
            label.setStyleSheet("font-size: 48px; font-weight: bold;")
            label.setAlignment(Qt.AlignCenter)


        # Виджеты для отображения случайных чисел
        self.number_label_1 = QLabel("0")
        self.number_label_2 = QLabel("0")
        # Настроим шрифты и выравнивание
        for label in [self.number_label_1, self.number_label_2]:
            label.setStyleSheet("""
                    font-size: 48pt; 
                    font-weight: bold; 
                    border: 2px solid black;  /* рамка толщиной 2 пикселя, черного цвета */
                    padding: 10px;            /* отступ внутри рамки, чтобы число было отступом */
                    background-color: yellow;
                """)
            label.setAlignment(Qt.AlignCenter)

        # Кнопки
        self.btn1 = QPushButton("Включить Компрессор", self)
        self.btn2 = QPushButton("Алгоритм", self)

        layout = QVBoxLayout()
        layout.addWidget(self.label_press)  # Заголовок "ДАВЛЕНИЕ"
        layout.addWidget(self.number_label_1)  # Первая рамка
        layout.addWidget(self.label_exit)  # Заголовок "ВЫХОД"
        layout.addWidget(self.number_label_2)  # Вторая рамка
        layout.addWidget(self.btn1)  # Первая кнопка
        self.btn1.clicked.connect(self.slave_modbus)
        layout.addWidget(self.btn2)  # Вторая кнопка
        self.btn2.clicked.connect(self.algoritm_modbus)

        self.setLayout(layout)

        self.warning_label = QLabel("WARNING", self)
        self.warning_label.setAlignment(Qt.AlignCenter)
        self.warning_label.setStyleSheet(
            "font-size: 72px; font-weight: bold; color: red; background-color: rgba(255, 255, 255, 200);")
        self.warning_label.setGeometry(0, 0, self.width(), self.height())
        self.warning_label.hide()  # по умолчанию скрыта


        # Связи
        self.btn1.clicked.connect(lambda: self.show_message("Кнопка 1 нажата"))
        self.btn2.clicked.connect(lambda: self.show_message("Кнопка 2 нажата"))

        self.warning_timer = QTimer()
        self.warning_timer.timeout.connect(self.blink_text)
        self.blink_state = False

        # Таймер для обновления чисел
        self.timer = QTimer()
        self.timer.timeout.connect(self.update_numbers)
        self.timer.start(500)  # обновлять каждые 500 мс


    def slave_modbus(self):
        global contentess
        self.btn1.setText(f'Компрессор ВКЛЮЧЕН {contentess + 1}')
        contentess += 1

    def resizeEvent(self, event):
        super().resizeEvent(event)
        self.warning_label.setGeometry(0, 0, self.width(), self.height())

    def algoritm_modbus(self):
        global contentess1
        shag = 2000
        final_shag = 10000
        minimal_shag = 500
        self.btn2.setText(f'АЛГОРИТМ ЗАПУЩЕН {contentess1 + 1}')
        contentess1 += 1


    def update_numbers(self):
        # Задаем случайные числа и отображаем
        num1 = 100 #random.randint(1, 100)
        num2 = random.randint(1, 100)
        # num1 = self.mb.read_holding_registers(address=4608, count=1, device_id=8)
        # num2 = self.mb.read_holding_registers(address=4610, count=1, device_id=8)
        self.number_label_1.setText(str(num1))
        self.number_label_2.setText(str(num2))

        if num1 == 100 or num2 == 100:
            self.start_warning()
        else:
            self.stop_warning()

    def show_message(self, message):
        print(message)  # Можно заменить на QMessageBox или другой способ уведомления

    def start_warning(self):
        if not self.warning_label.isVisible():
            self.warning_label.show()
        self.warning_timer.start(500)  # 0.5 сек
        self.blink_state = False

    def stop_warning(self):
        if self.warning_timer.isActive():
            self.warning_timer.stop()
        self.warning_label.hide()

    def blink_text(self):
        # Меняем цвет текста
        if self.blink_state:
            # желтый
            self.warning_label.setStyleSheet("font-size: 72px; font-weight: bold; color: yellow; background-color: rgba(255, 255, 255, 200);")
        else:
            # красный
            self.warning_label.setStyleSheet("font-size: 72px; font-weight: bold; color: red; background-color: rgba(255, 255, 255, 200);")
        self.blink_state = not self.blink_state

    def close_and_notify(self):
        """Обработчик нажатия кнопки 'Закрыть'."""
        print("Closing SecondMobusWindow...")
        self.mb.disconnect()  # Отключаемся от Modbus
        self.closed.emit()
        self.close()

    def closeEvent(self, event):
        """Перехватываем событие закрытия окна."""
        # self.log_window.log_message(
        #     f"Закрыто окно с постоянным чтением регистров NumberWindow",
        #     context="NumbersWindow",
        #     session_key=self.current_session_id)
        self.timer.stop()
        self.close_and_notify()
        event.accept()

# --- Главное окно ---

class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Программа анализа данных и визуализации")
        self.resize(1000, 700)
        self.debug_mode = False
        init_db()
        self.imported_time = []
        self.imported_value = []
        self.log_window = LogWindow(self, log_file=LOG_FILE_NAME)
        self.log_window.hide()
        self.current_session_id = None
        self.numbers_window = None # переменная для окна
        self.numbers_window2 = None
        self.btn_manager = None
        self.registers_window = None
        self.data_file_path = 'common.json'
        self.data = {}
        self.session_manager = SessionManagerController()
        self.session_active = False
        self.widget = QWidget()
        self.layout = QVBoxLayout()

        self.time_label = QLabel(f"Время начала работы программы:{datetime.date(datetime.now())} - {datetime.now().strftime("%H:%M:%S")}")
        self.layout.addWidget(self.time_label)

        # Графики
        self.top_plot = pg.PlotWidget(title="Выходное Давление")
        self.bottom_plot = pg.PlotWidget(title="Входное  Выходное  Между регуляторами Команда 1")
        self.top_plot.setTitle('<span style="color: blue;">Выходное Давление</span>')
        self.bottom_plot.setTitle(
            '<span style="color: black;">Входное</span> <span style="color: blue;">Выходное</span>'
            '  <span style="color: red;">Между регуляторами</span> < span style="color: yellow;">Команда 1</span>'
        )
        self.top_plot.setBackground((230, 230, 230))
        self.bottom_plot.setBackground((230, 230, 230))
        self.layout.addWidget(self.top_plot)
        self.layout.addWidget(self.bottom_plot)

        settings = self.menuBar()
        menubar = self.menuBar()
        logger = self.menuBar()
        bd_ = self.menuBar()
        timer_ = self.menuBar()
        file_menu = menubar.addMenu("File")
        setting_menu = settings.addMenu("Settings")
        logger_menu = logger.addMenu("Logger")
        bd_menu = bd_.addMenu('Tools')
        menu_time = timer_.addMenu('Timer')

        self.btn_open_sec_win = QAction("Открыть окно с рандомными числами", self)
        self.btn_open_sec_win.triggered.connect(self.open_random_window)
        menu_time.addAction(self.btn_open_sec_win)

        self.random_window = None

        self.timer_number = QAction('Таймер', self)
        self.timer_number.triggered.connect(self.timer_t)
        menu_time.addAction(self.timer_number)

        self.bd_drop_action = QAction('Выбрать график', self)
        self.bd_drop_action.triggered.connect(self.bd_drop_pass)
        bd_menu.addAction(self.bd_drop_action)

        self.action_open_log = QAction("Открыть журнал", self)
        self.action_open_log.triggered.connect(self.open_log_window)
        logger_menu.addAction(self.action_open_log)

        self.action_clear_log = QAction("Очистить журнал", self)
        self.action_clear_log.triggered.connect(self.clear_log_action_triggered)
        logger_menu.addAction(self.action_clear_log)


        self.modbus_setting = QAction("Открыть настройки MODBUS соединения")
        setting_menu.addAction(self.modbus_setting)
        self.modbus_setting.triggered.connect(self.open_modbus_settings)

        self.clear_db_action = QAction("Очистить базу данных (пароль)", self)
        setting_menu.addAction(self.clear_db_action)
        self.clear_db_action.triggered.connect(self._open_clear_db_dialog)

        self.register_config_action = QAction("Настройки Регистров", self)
        setting_menu.addAction(self.register_config_action)
        self.register_config_action.triggered.connect(self.open_register_settings)

        # --- НОВОЕ МЕНЮ HELP ---
        help_menu = menubar.addMenu("Help")
        self.action_show_help = QAction("Справка", self)
        help_menu.addAction(self.action_show_help)
        self.action_show_help.triggered.connect(self.show_help_window)

        self.current_modbus_config = {
            'port': 'COM5',  # пример текущих значений
            'framer': 'rtu',
            'baudrate': 9600,
            'parity': 'E',
            'stopbits': 1,
            'bytesize': 8,
            'timeout': 1.0,
            'device_id': 5
        }


        self.action_clear_table = QAction("Очистить данные графиков")
        file_menu.addAction(self.action_clear_table)
        self.action_clear_table.triggered.connect(self.clear_common_file_action)

        self.action_open_numbers = QAction("Открыть числа")
        file_menu.addAction(self.action_open_numbers)
        self.action_open_numbers.triggered.connect(self.open_numbers_window)

        self.action_start_session = QAction("Начать сбор данных")
        file_menu.addAction(self.action_start_session)
        self.action_start_session.triggered.connect(self.open_input_dialogs)

        self.action_open_session = QAction("Открыть список сессий")
        file_menu.addAction(self.action_open_session)
        self.action_open_session.triggered.connect(self.open_session_window)

        # self.action_naladki = QAction("Режим наладки")
        # file_menu.addAction(self.action_naladki)
        # self.action_naladki.triggered.connect(self.toggle_debug_mode)

        self.action_start_stop = QAction("Start/Stop Вставки данных")
        file_menu.addAction(self.action_start_stop)
        self.action_start_stop.triggered.connect(self.toggle_insertion)

        self.action_export_graph = QAction("Экспорт графика в Word")
        file_menu.addAction(self.action_export_graph)
        self.action_export_graph.triggered.connect(self.export_graph_to_word)

        self.action_export_excel = QAction("Экспорт данных в Excel")
        file_menu.addAction(self.action_export_excel)
        self.action_export_excel.triggered.connect(self.export_data_to_excel)

        self.action_import_excel = QAction("Импортировать из Excel")
        file_menu.addAction(self.action_import_excel)
        self.action_import_excel.triggered.connect(self.import_data_from_excel)

        self.action_exit = QAction("Выход")
        file_menu.addAction(self.action_exit)
        self.action_exit.triggered.connect(self.close)


        self.btn_clear_table = QPushButton("Очистить данные графиков")
        self.layout.insertWidget(0, self.btn_clear_table)  # вставляем в верхнюю часть макета

        # Кнопки управления
        self.btn_open_numbers = QPushButton("Открыть числа")
        # self.pushButton_naladki = QPushButton("Режим наладки")
        # self.layout.addWidget(self.pushButton_naladki)
        # self.pushButton_naladki.clicked.connect(self.toggle_debug_mode)
        self.btn_start_stop = QPushButton("Start/Stop Вставки данных")
        self.btn_export_graph = QPushButton("Экспорт графика в Word")
        self.btn_export_excel = QPushButton("Экспорт данных в Excel")
        self.btn_import_excel = QPushButton("Импортировать из Excel")
        self.layout.addWidget(self.btn_import_excel)
        self.btn_import_excel.clicked.connect(self.import_data_from_excel)
        self.btn_exit = QPushButton("Выход")


        pg.setConfigOptions(antialias=True)

        self.setup_graph(self.top_plot)
        self.setup_graph(self.bottom_plot)
        self.setup_lines_and_styles()

        self.bottom_line1_visible = True
        self.bottom_line2_visible = True
        self.bottom_line3_visible = True
        self.bottom_line4_visible = True
        self.bottom_line5_visible = True

        # 2. Для хранения состояния видимости линии
        self.layout.insertWidget(1, self.btn_open_numbers)  # разместите там, где удобно
        self.btn_open_numbers.clicked.connect(self.open_numbers_window)

        button_h_layout = QHBoxLayout()

        self.btn_line1_toggle = QPushButton("Скрыть Входное Давление", self)
        self.btn_line1_toggle.clicked.connect(self.toggle_bottom_line1_visibility)
        button_h_layout.addWidget(self.btn_line1_toggle)  # Добавляем в горизонтальный layout

        # Кнопка для Линии 2
        self.btn_line2_toggle = QPushButton("Скрыть Между Регуляторами", self)
        self.btn_line2_toggle.clicked.connect(self.toggle_bottom_line2_visibility)
        button_h_layout.addWidget(self.btn_line2_toggle)  # Добавляем в горизонтальный layout

        # Кнопка для Линии 3
        self.btn_line3_toggle = QPushButton("Скрыть Команда 1 Давление", self)
        self.btn_line3_toggle.clicked.connect(self.toggle_bottom_line3_visibility)
        button_h_layout.addWidget(self.btn_line3_toggle)

        self.btn_line4_toggle = QPushButton("Скрыть Выходное Давление", self)
        self.btn_line4_toggle.clicked.connect(self.toggle_bottom_line4_visibility)
        button_h_layout.addWidget(self.btn_line4_toggle)

        self.btn_line5_toggle = QPushButton("Скрыть Выходное Давление2", self)
        self.btn_line5_toggle.clicked.connect(self.toggle_bottom_line5_visibility)
        button_h_layout.addWidget(self.btn_line5_toggle)

        self.layout.insertWidget(2, QWidget())  # Вставляем пустой виджет, чтобы занять позицию 2
        self.layout.itemAt(2).widget().setLayout(button_h_layout)

        # self.open_manager_btn = QPushButton("Открыть менеджер кнопок", self)
        # self.layout.insertWidget(4, self.open_manager_btn)
        # self.open_manager_btn.clicked.connect(self.show_button_manager)
        self.layout.addWidget(self.btn_start_stop)
        self.layout.addWidget(self.btn_export_graph)
        self.layout.addWidget(self.btn_export_excel)
        self.layout.addWidget(self.btn_exit)

        # Для очистки графиков

        self.widget.setLayout(self.layout)
        self.setCentralWidget(self.widget)

        # Связи
        self.btn_start_stop.clicked.connect(self.toggle_insertion)
        self.btn_export_graph.clicked.connect(self.export_graph_to_word)
        self.btn_export_excel.clicked.connect(self.export_data_to_excel)
        self.btn_exit.clicked.connect(self.close)
        self.btn_clear_table.clicked.connect(self.clear_common_file_action)


        # Поток вставки данных
        self.insert_thread = None

        # Таймер для обновления UI
        self.timer = QTimer()
        self.timer.timeout.connect(self.update_ui)
        self.timer.start(1000)

        self.help_window = None

    @pyqtSlot()  # Декоратор pyqtSlot() рекомендуется для методов, вызываемых через сигналы
    def show(self):
        print("MainWindow: Метод show() вызван. Показываем окно.")
        # Вызываем родительский метод show(), чтобы сделать окно видимым
        super().show()

    def open_random_window(self):
        if self.random_window is None or not self.random_window.isVisible():
            self.random_window = SecondModbusWindow()
        self.random_window.show()

    def timer_t(self):
        self.timer_window = TimerWindow()
        self.timer_window.show()

    def show_help_window(self):
        """ Открывает или фокусирует окно справки """
        if self.help_window is None:
            self.help_window = HelpWindow(self) # Передаем self как родителя
        self.help_window.show()
        self.help_window.raise_() # Приподнимает окно наверх
        self.help_window.activateWindow() # Активирует окно

    def bd_drop_pass(self):
        filename, _ = QFileDialog.getOpenFileName(self, "Выберите JSON файл", "", "JSON Files (*.json);;All Files (*)")
        if not filename:
            return  # Пользователь отменил выбор

        try:
            # Читаем содержимое выбранного файла
            with open(filename, 'r', encoding='utf-8') as f:
                data = json.load(f)
        except Exception as e:
            QMessageBox.warning(self, "Ошибка", f"Не удалось прочитать файл: {e}")
            return

        # Записываем данные в common.json
        try:
            with open(COMMON_FILE_PATH2, 'w', encoding='utf-8') as f_common:
                json.dump(data, f_common, ensure_ascii=False, indent=4)
            QMessageBox.information(self, "Успех", "Данные успешно скопированы в common.json")
        except Exception as e:
            QMessageBox.warning(self, "Ошибка", f"Не удалось записать в common.json: {e}")

    def save_to_json(self):
        try:
            with open(DATA_JSON_FILE, 'w') as f:
                json.dump(self.data, f)
            print("Данные успешно сохранены.")
        except Exception as e:
            print(f"Ошибка при сохранении: {e}")

    def open_input_dialogs(self):
        # Создаем диалоговое окно для ввода min и max давления, процента
        dialog = QDialog()
        layout = QVBoxLayout()

        label_min = QLabel("Введите min давление:")
        input_min = QLineEdit()
        label_max = QLabel("Введите время для анализа:")
        input_max = QLineEdit()
        label_percent = QLabel("Введите процент превышения:")
        input_percent = QLineEdit()

        btn_ok = QPushButton("Запуск")
        layout.addWidget(label_min)
        layout.addWidget(input_min)
        layout.addWidget(label_max)
        layout.addWidget(input_max)
        layout.addWidget(label_percent)
        layout.addWidget(input_percent)
        layout.addWidget(btn_ok)

        dialog.setLayout(layout)

        def on_ok():
            # Сохраняем введенные данные в json или переменные
            self.data['min_pressure'] = input_min.text()
            self.data['max_pressure'] = input_max.text()
            self.data['exceed_percent'] = input_percent.text()
            self.save_to_json()



            dialog.accept()
        btn_ok.clicked.connect(on_ok)
        dialog.exec_()
        self.plot_avg_val3_last_300()

    def plot_avg_val3_last_300(self):
        with _COMMON_WRITE_LOCK:
            try:
                # 1. Загрузить данные из файла
                with open(COMMON_FILE_PATH2, 'r', encoding='utf-8') as f:
                    data = json.load(f)
            except (FileNotFoundError, json.JSONDecodeError):
                data = []

        timer_of_list = int(self.data['max_pressure'])
        # 2. Взять последние 300 значений (или меньше)
        last_300 = data[-timer_of_list:] if len(data) > timer_of_list else data

        if not last_300:
            print("Данных для построения нет")
            return

        # 3. Распарсить времена и val3
        times = []
        val3_list = []

        for entry in last_300:
            time_str = entry.get('time')
            # Подготавливаем время, не трогаем, просто переводим для графика
            try:
                t = datetime.fromisoformat(time_str).timestamp()
            except Exception:
                continue

            vals = entry.get('value', [0, 0, 0, 0, 0])
            val3 = vals[2] if len(vals) > 2 else 0
            times.append(t)
            val3_list.append(val3)

        if not val3_list:
            print("Нет значений val3 для построения")
            return

            # Среднее арифметическое val3
        avg_val3 = sum(val3_list) / len(val3_list)

        print(f"Среднее значение val3 последних {len(val3_list)} точек: {avg_val3}")

        # Удаляем старые линии (подстройте под ваш код и имена линий)
        for attr in ['top_line', 'bottom_line1', 'bottom_line2', 'bottom_line3', 'bottom_line4', 'bottom_line5',
                     'new_line']:
            if hasattr(self, attr):
                line = getattr(self, attr)
                try:
                    self.top_plot.removeItem(line)
                    self.bottom_plot.removeItem(line)
                except Exception:
                    pass
                delattr(self, attr)

        procent = self.data['exceed_percent']
        print(procent)
        print(type(procent))

        # Создаем список из avg_val3 повторённого столько раз, сколько точек времени
        avg_line = [avg_val3] * len(times)
        v_procent = [avg_val3 + (avg_val3 / 100) * (int(procent))] * len(times)
        n_procent = [avg_val3 - (avg_val3 / 100) * (int(procent))] * len(times)
        val3_float = val3_list
        # Рисуем горизонтальную линию на top_plot
        # Пример с pyqtgraph:
        self.avg_val3_line3 = self.bottom_plot.plot(times, val3_float, pen=pg.mkPen(color='yellow', width=4))
        self.avg_val3_line1 = self.bottom_plot.plot(times, v_procent, pen=pg.mkPen(color='red', width=3))
        self.avg_val3_line = self.bottom_plot.plot(times, avg_line, pen=pg.mkPen(color='b', width=4))  # blue линия
        self.avg_val3_line2 = self.bottom_plot.plot(times, n_procent, pen=pg.mkPen(color='red', width=3))

        print("Построена горизонтальная линия среднего val3")



    def log_action(self, message, level="INFO", context="Unknown", session_key=None):
        """
        Записывает действие в лог, используя текущий сеанс, если session_key не указан.
        """
        if session_key is None:
            session_key = self.current_session_id if self.current_session_id else self.log_window.NO_SESSION_KEY

        # Передаем контекст и ключ сеанса в LogWindow
        self.log_window.log_message(message, level, context, session_key=session_key)

        if self.debug_mode:
            print(f"[{level}] [{context}] [Session: {session_key}] {message}")

    def open_log_window(self):
        self.log_action("Открыто окно журнала действий.", context="MenuBar", session_key=self.current_session_id)
        if not self.log_window.isVisible():
            self.log_window.show()
            self.log_window.raise_()
            self.log_window.activateWindow()
            # Обновляем комбобокс после показа, чтобы подгрузить все сеансы
            self.log_window.update_session_combo()

    def clear_log_action_triggered(self):
        self.log_action("Запрошена очистка журнала через меню.", context="MenuBar", session_key=self.current_session_id)
        self.log_window.clear_log()
        # После очистки логгера, нужно обновить комбобокс
        if self.log_window:
            self.log_window.update_session_combo()

    def open_modbus_settings(self):
        # Создаём диалог с текущими настройками
        self.log_action("Открытие настроек MODBUS.", context="MenuBar", session_key=self.current_session_id)
        dlg = ConnectionSettingsDialog(current_config=self.current_modbus_config, parent=self)
        # Подключаем слот на получение новых настроек из сигнала
        dlg.config_applied.connect(self.on_modbus_config_applied)
        dlg.exec_()  # Показываем модально

    def open_register_settings(self):
        """Открывает окно настроек регистров."""
        self.log_action("Открытие настроек регистров.", context="MenuBar", session_key=self.current_session_id)
        if self.registers_window is None:
            self.registers_window = RegisterSettingsWindow(self)

        # Перед показом окна, убедимся, что оно обновлено
        # (Это может быть полезно, если окно уже было открыто и закрыто)
        self.registers_window.load_registers() # Перезагружаем данные
        self.registers_window.raise_() # Поднимаем окно на передний план
        self.registers_window.activateWindow() # Делаем его активным
        self.registers_window.show()

    def _verify_password(self, password: str) -> bool:
        """
        Проверка пароля для очистки базы.
        Источник пароля можно перенастроить:
        - через переменные окружения DB_CLEANER_PASSWORD или DB_CLEANER_PASSWORD_HASH
        - через конфигурационный файл
        В этом примере реализован безопасный способ через HASH (если доступен),
        иначе простая строка по умолчанию (менее безопасно).
        """
        try:
            # Безопасный вариант: сравнение хеша
            import hashlib
            expected_hash = os.environ.get("DB_CLEANER_PASSWORD_HASH")
            if expected_hash:
                return hashlib.sha256(password.encode()).hexdigest() == expected_hash

            # Альтернатива без хеша: сравнить с переменной окружения
            expected = os.environ.get("DB_CLEANER_PASSWORD")
            if expected:
                return password == expected

            # Фолбэк: дефолтный пароль (не рекомендуется в продакшн)
            default = "admin"
            return password == default
        except Exception:
            return False

    def _open_clear_db_dialog(self):
        """Открывает диалог ввода пароля и при успешной аутентификации очищает БД."""
        self.log_action("Открытие поля ввода пароля для удаление базы данных!", context="MenuBar", session_key=self.current_session_id)
        dlg = PasswordDialog(self, 'Введите пароль:')
        if dlg.exec_() == QDialog.Accepted:
            password = dlg.password or ""
            if self._verify_password(password):
                self._clear_database()
                QMessageBox.information(self, "Готово", "База данных очищена.")
                self.log_action(f"Готово, База данных очищена!", context="MenuBar",
                                session_key=self.current_session_id)
            else:
                QMessageBox.warning(self, "Неверный пароль", "Неправильный пароль.")
                self.log_action(f"Неверный пароль при попытке очистке БАЗЫ ДАННЫХ", context="MenuBar",
                                session_key=self.current_session_id)

    def _clear_database(self):
        """ Очистка всех пользовательских таблиц в PostgreSQL (сбрасываем идентификаторы). Используется существующая функция get_db_connection(). """
        self.log_action("Попытка удаления всех данных из базы данных", context="MenuBar", session_key=self.current_session_id)
        try:
            conn = get_db_connection()
            if conn is None:
                raise RuntimeError("Не удалось установить соединение с БД PostgreSQL.")
                # noinspection PyUnreachableCode
            with conn:
                with conn.cursor() as cur:
                        # Получаем все таблицы в схеме public
                    cur.execute("""
                        SELECT tablename
                        FROM pg_tables
                        WHERE schemaname = 'public';
                    """)
                    tables = [row[0] for row in cur.fetchall()]
                    self.log_action("Успешная попытка. База данных очищена", context="MenuBar",session_key=self.current_session_id)
                    if not tables:
                        return

                # Собираем корректно раскрытые имена таблиц и очищаем их
                    quoted = ", ".join([f'"{t}"' for t in tables])
                    cur.execute(f"TRUNCATE TABLE {quoted} RESTART IDENTITY CASCADE;")

            conn.close()
        except Exception as e:
            QMessageBox.warning(self, "Ошибка", f"Не удалось очистить БД: {e}")
            self.log_action(f"Ошибка очистки БД: {e}", context="MenuBar",
                            session_key=self.current_session_id)

    def on_modbus_config_applied(self, cfg):
        # Обновляем текущие настройки
        self.log_action("Приняты новые установки соединения ModBus", context="MenuBar", session_key=self.current_session_id)
        self.current_modbus_config = cfg
        print("Приняты новые настройки MODBUS:", cfg)


    def setup_graph(self, graph):
        """Настраиваем шрифты и подписи осей один раз при инициализации."""
        font = QFont()
        font.setPointSize(16)
        font.setBold(True)

        # Настройка боковой оси (Y)
        axis_y = graph.getAxis('left')
        axis_y.setLabel('Значение', font=font, color='black')
        axis_y.setTickFont(font)

        # Настройка нижней оси (X)
        axis_x = graph.getAxis('bottom')
        axis_x.setLabel('Время', font=font, color='black')
        axis_x.setTickFont(font)
        self.log_action("Успешная настройка осей графиков", context="MenuBar", session_key=self.current_session_id)

    def start_new_session(self, duration_minutes=300):
        self.log_action("Отрыта новая сессия.", context="MenuBar", session_key=self.current_session_id)
        session_id, file_path = create_session(duration_minutes)
        self.current_session_id = session_id
        self.data_file_path = file_path
        print(f"Новая сессия: {session_id}, файл: {file_path}")

        # Инициализация менеджера
        if self.session_manager is None:
            self.session_manager = SessionManagerApp()
        self.session_manager.start_session()
        self.session_active = True
        self.btn_start_stop.setText("Остановить вставку")

    def load_current_session_data(self):
        self.log_action("Успешная загрузка всех возможных сессий", context="MenuBar", session_key=self.current_session_id)
        if self.current_session_id and self.data_file_path:
            times, val1, val2, val3, val4 = get_session_data(self.current_session_id, self.data_file_path)
            return times, val1, val2, val3, val4, val5
        else:
            return [], [], [], [], [], []

    def clear_top_graph(self):
        self.top_line.setData([], [])

    def clear_bottom_graph(self):
        self.bottom_line1.setData([], [])
        self.bottom_line2.setData([], [])

    def show_button_manager(self):
        self.log_action("Открытие менеджера кнопок", context="MenuBar", session_key=self.current_session_id)
        if self.btn_manager is None:
            self.btn_manager = ButtonManager(self, log_window=self.log_window)
            self.btn_manager.closed.connect(self.on_button_manager_closed)
        self.btn_manager.show()

    def on_button_manager_closed(self):
        self.log_action("Закрытие менеджера кнопок", context="MenuBar", session_key=self.current_session_id)
        self.btn_manager = None

    def toggle_bottom_line1_visibility(self):
        """Переключение видимости bottom_line1 и смена текста кнопки."""
        if hasattr(self, 'bottom_line1') and self.bottom_line1:
            self.bottom_line1_visible = not self.bottom_line1_visible
            self.bottom_line1.setVisible(self.bottom_line1_visible)

            if self.bottom_line1_visible:
                self.bottom_line1.setPen(pg.mkPen(color='black', width=4))  # Вернуть синий цвет
                self.btn_line1_toggle.setText("Скрыть Входное Давление")
                self.log_action("Была ПОКАЗАНА линия Входного Давления", context="MenuBar", session_key=self.current_session_id)
            else:
                # line.setPen(None) # Можно убрать перо, чтобы линия исчезла
                # Или установить прозрачное перо, чтобы сохранить возможность вернуть цвет
                self.bottom_line1.setPen(
                    pg.mkPen(color='black', width=4, alpha=0))  # Делаем линию невидимой, но перо сохраняем
                self.btn_line1_toggle.setText("Показать Входное Давление")
                self.log_action("Была СКРЫТА линия Входного давления", context="MenuBar", session_key=self.current_session_id)

    def toggle_bottom_line2_visibility(self):
        """Переключение видимости bottom_line2 и смена текста кнопки."""
        if hasattr(self, 'bottom_line2') and self.bottom_line2:
            self.bottom_line2_visible = not self.bottom_line2_visible
            self.bottom_line2.setVisible(self.bottom_line2_visible)

            if self.bottom_line2_visible:
                self.bottom_line2.setPen(pg.mkPen(color='r', width=4))  # Вернуть красный цвет
                self.btn_line2_toggle.setText("Скрыть Между Регуляторами")
                self.log_action("Была ПОКАЗАНА линия Между Регуляторами", context="MenuBar", session_key=self.current_session_id)
            else:
                self.bottom_line2.setPen(pg.mkPen(color='r', width=4, alpha=0))  # Делаем линию невидимой
                self.btn_line2_toggle.setText("Показать Между Регуляторами")
                self.log_action("Была СКРЫТА линия Между Регуляторами", context="MenuBar", session_key=self.current_session_id)

    def toggle_bottom_line3_visibility(self):
        """Переключение видимости bottom_line3 и смена текста кнопки."""
        if hasattr(self, 'bottom_line3') and self.bottom_line3:
            self.bottom_line3_visible = not self.bottom_line3_visible
            self.bottom_line3.setVisible(self.bottom_line3_visible)

            if self.bottom_line3_visible:
                self.bottom_line3.setPen(pg.mkPen(color='yellow', width=4))  # Вернуть черный цвет
                self.btn_line3_toggle.setText("Скрыть Команда 1")
                self.log_action("Была ПОКАЗАНА линия Команда 1", context="MenuBar", session_key=self.current_session_id)
            else:
                self.bottom_line3.setPen(pg.mkPen(color='yellow', width=4, alpha=0))  # Делаем линию невидимой
                self.btn_line3_toggle.setText("Показать Команда 1")
                self.log_action("Была СКРЫТА линия Команда 1", context="MenuBar", session_key=self.current_session_id)

    def toggle_bottom_line4_visibility(self):
        """Переключение видимости bottom_line4 и смена текста кнопки."""
        if hasattr(self, 'bottom_line4') and self.bottom_line4:
            self.bottom_line4_visible = not self.bottom_line4_visible
            self.bottom_line4.setVisible(self.bottom_line4_visible)

            if self.bottom_line4_visible:
                self.bottom_line4.setPen(pg.mkPen(color='b', width=4))  # Вернуть желтый цвет
                self.btn_line4_toggle.setText("Скрыть Выходное Давление")
                self.log_action("Была ПОКАЗАНА линия Входного Давления", context="MenuBar", session_key=self.current_session_id)
            else:
                self.bottom_line4.setPen(pg.mkPen(color='b', width=4, alpha=0))  # Делаем линию невидимой
                self.btn_line4_toggle.setText("Показать Выходное Давление")
                self.log_action("Была СКРЫТА линия Входного Давления", context="MenuBar", session_key=self.current_session_id)

    def toggle_bottom_line5_visibility(self):
        """Переключение видимости bottom_line5 и смена текста кнопки."""
        if hasattr(self, 'bottom_line5') and self.bottom_line5:
            self.bottom_line5_visible = not self.bottom_line5_visible
            self.bottom_line5.setVisible(self.bottom_line5_visible)

            if self.bottom_line5_visible:
                self.bottom_line5.setPen(pg.mkPen(color='g', width=4))  # Вернуть зелёный цвет цвет
                self.btn_line5_toggle.setText("Скрыть Выходное Давление 2")
                self.log_action("Была ПОКАЗАНА линия Входного Давления", context="MenuBar", session_key=self.current_session_id)
            else:
                self.bottom_line5.setPen(pg.mkPen(color='g', width=4, alpha=0))  # Делаем линию невидимой
                self.btn_line5_toggle.setText("Показать Выходное Давление 2")
                self.log_action("Была СКРЫТА линия Входного Давления", context="MenuBar", session_key=self.current_session_id)

    def open_numbers_window(self):
        ModbusClientSingleton().disconnect()
        # Открываем NumbersWindow и передаём текущие настройки
        """Открывает окно NumbersWindow."""
        self.log_action("Попытка открыть окно NumbersWindow.",
                        context="MainWindow")  # Используем общий метод логирования
        if self.numbers_window is None or not self.numbers_window.isVisible():
            self.numbers_window = NumbersWindow(self,
                                                log_window=self.log_window,
                                                current_session_id=self.current_session_id,
                                                cfg=self.current_modbus_config)
            self.numbers_window.closed.connect(self.on_numbers_window_closed)
            self.log_action("Окно NumbersWindow открыто.", context="MainWindow")
        else:
            self.numbers_window.set_connection_parameters(self.current_modbus_config)
            self.log_action("Окно NumbersWindow уже открыто.", context="MainWindow")
        self.numbers_window.show()


    def open_session_window(self):
        app = self.session_manager.get_app()
        self.log_action("Открыто окно с сессиями", context="MenuBar", session_key=self.current_session_id)
        if app is None or not app.isVisible(): # Если нет окна или оно скрыто — покажем через контроллер
            app = self.session_manager.show_app()
            app.closed.connect(self.on_session_manager_closed)  # если нужно реагировать на закрытие
            self.log_action("Закрыто окно с сессиями", context="MenuBar", session_key=self.current_session_id)
        else: # Просто переключим фокус на уже открытое окно
            app.raise_()
            app.activateWindow()
        return app

    def on_session_manager_closed(self):  # Обновляем состояние кнопки/галочки
        self.session_active = False
        self.btn_start_stop.setText("Start/Stop Вставки данных") # Дополнительно можно очистить состояние, если нужно # например:
        self.session_manager.app = None # не обязательно, сигнал закрытия может это сделать


    def restore_after_numbers_window(self):
        # Восстанавливаем интерфейс и вставки
        self.unblock_insertion()

    def on_numbers_window_closed(self):
        # Разблокируем интерфейс и вставку
        self.unblock_insertion()
        self.numbers_window = None
        singleton = ModbusClientSingleton()
        singleton.configure(**self.current_modbus_config)
        singleton.connect()

    def block_insertion(self):
        """Останавливает поток вставки, если он запущен, и блокирует интерфейс."""
        if hasattr(self, 'insert_thread') and self.insert_thread and self.insert_thread.isRunning():
            self.insert_thread.stop()
            self.insert_thread.wait()
            self.insert_thread = None
            self.btn_start_stop.setText("Start/Stop Вставки данных")
        self.setEnabled(False)  # блокируем весь интерфейс

    def unblock_insertion(self):
        """Разблокирует интерфейс и запускает вставку, если она должна быть активна."""
        self.setEnabled(True)
        # По желанию, можно автоматически запускать вставку:
        # self.toggle_insertion()

    def clear_both_graph(self):
        self.top_plot.clear()
        self.bottom_plot.clear()
        self.top_plot.setBackground('w')
        self.bottom_plot.setBackground('w')

    def toggle_insertion(self):
        if self.session_active:
            self.session_manager.stop_session()
            self.session_active = False
            self.btn_start_stop.setText("Start/Stop Вставки данных")
            self.log_action("Остановлена вставка данных на графики", context="MenuBar", session_key=self.current_session_id)
        else:
            self.session_manager.start_session()  # теперь использует существующее окно или создаёт новое
            self.session_active = True
            self.btn_start_stop.setText("Остановить вставку")
            self.log_action("Начата вставка данных на графики", context="MenuBar", session_key=self.current_session_id)

        # Для визуального переключателя, если нужно
        app = self.session_manager.get_app()
        if app:
            if not app.isVisible():
                app.show()
            app.raise_()
            app.activateWindow()

    def toggle_debug_mode(self):
        self.debug_mode = not self.debug_mode
        mode_text = "Режим наладки" if self.debug_mode else "Обычный режим"
        self.pushButton_naladki.setText(mode_text)
        print(f"Текущий режим: {mode_text}")

        # Обновление графиков в режиме наладке
        self.clear_top_graph()
        self.clear_bottom_graph()
        if hasattr(self, 'imported_time') and hasattr(self, 'imported_value') and hasattr(self, 'imported_value2'):
            self.plot_data(self.imported_time, self.imported_value, self.top_plot)
            self.plot_data(self.imported_time, self.imported_value, self.bottom_plot)

    def clear_common_file_action(self):
        """Обработчик кнопки очистки общего файла."""
        clear_common_file()
        QMessageBox.information(self, "Готово", "Общий JSON очищен.")
        self.log_action("Был очищен общий json файл", context="MenuBar", session_key=self.current_session_id)

    def setup_lines_and_styles(self):
        """
        Создаем линии, которые позже будем обновлять.
        """
        self.top_line = self.top_plot.plot([], [], pen=pg.mkPen(color='b', width=4))
        self.bottom_line1 = self.bottom_plot.plot([], [], pen=pg.mkPen(color='black', width=4))
        self.bottom_line2 = self.bottom_plot.plot([], [], pen=pg.mkPen(color='r', width=4))
        self.bottom_line3 = self.bottom_plot.plot([], [], pen=pg.mkPen(color='yellow', width=4))
        self.bottom_line4 = self.bottom_plot.plot([], [], pen=pg.mkPen(color='b', width=4))
        self.bottom_line5 = self.bottom_plot.plot([], [], pen=pg.mkPen(color='green', width=4))

        # Привязываем сигнал изменения диапазона оси X
        self.bottom_plot.getViewBox().sigRangeChanged.connect(self.on_bottom_range_changed)

        self.log_action("Успешно установлены все стили графиков", context="MenuBar",
                        session_key=self.current_session_id)

    def on_bottom_range_changed(self, view_box, ranges):
        """Сохраняет диапазон X, выбранный пользователем (при зуме/прокрутке)."""
        try:
            x_range, _ = ranges
            self.current_x_range = tuple(x_range)
        except Exception as e:
            print(f"Ошибка при сохранении диапазона X: {e}")

    def plot_data(self, times, values, graph):
        """
        Обновляет линию Graph, которая уже создана в setup_lines_and_styles().
        """
        try:
            if hasattr(graph, 'setData'):
                if len(times) > 0 and len(values) > 0:
                    x = np.array(times)
                    y = np.array(values)
                    graph.setData(x, y)
                else:
                    # Очистка линии (убираем линию)
                    graph.setData([], [])
            else:
                print("Переданный объект графика не имеет метода setData")
        except Exception as e:
            print(f"Ошибка при отображении данных: {e}")

    def plot_bottom_data(self, times, val1, val2, val3, val4, val5):
        """
        Обновляем существующие линии на нижнем графике.
        """
        try:
            if hasattr(self, 'bottom_line1'):
                self.bottom_line1.setData(times, val1)
            if hasattr(self, 'bottom_line2'):
                self.bottom_line2.setData(times, val2)
            if hasattr(self, 'bottom_line3'):
                self.bottom_line3.setData(times, val3)
            if hasattr(self, 'bottom_line4'):
                self.bottom_line4.setData(times, val4)
            if hasattr(self, 'bottom_line5'):
                self.bottom_line5.setData(times, val5)
        except Exception as e:
            print(f"Ошибка при отображении нижних линий: {e}")

    def update_ui(self):
        # common_path = os.path.join(BASE_PATH, 'common.json')

        # 1. Читаем данные из файла
        try:
            with _COMMON_WRITE_LOCK:
                with open(COMMON_FILE_PATH2, 'r', encoding='utf-8') as f:
                    data = json.load(f)
        except (FileNotFoundError, json.JSONDecodeError):
            data = []

        # 2. Парсим время и значения
        items = []
        for entry in data:
            time_str = entry.get('time')
            if not time_str:
                continue
            try:
                t = datetime.fromisoformat(time_str).timestamp()
            except ValueError:
                continue

            v = entry.get('value', [0, 0, 0, 0, 0])
            if isinstance(v, list) and len(v) >= 5:
                a, b, c, d, e = v[0], v[1], v[2], v[3], v[4]
            else:
                a, b, c, d, e = 0, 0, 0, 0, 0
            items.append((t, a, b, c, d, e))

        # 3. Сортируем данные по времени
        items.sort(key=lambda x: x[0])
        times = [it[0] for it in items]
        val1 = [it[1] for it in items]
        val2 = [it[2] for it in items]
        val3 = [it[3] for it in items]
        val4 = [it[4] for it in items]
        val5 = [it[5] for it in items]

        # 4. Сохраняем для дальнейшего использования
        self.times = times
        self.val1 = val1
        self.val2 = val2
        self.val3 = val3
        self.val4 = val4
        self.val5 = val5

        # 5. Верхний график — последние 100 точек
        data_top_slice = slice(-100, None)
        times_top = np.array(times)[data_top_slice] if times else np.array([])
        values_top = np.array(val4)[data_top_slice] if val4 else np.array([])

        if hasattr(self, 'top_line'):
            self.plot_data(times_top, values_top, self.top_line)

        # 6. Нижний график — все данные
        if hasattr(self, 'bottom_line1'):
            self.plot_bottom_data(times, val1, val2, val3, val4, val5)

        # 7. Функции для форматирования времени и генерации тиков
        def timestamp_to_str(ts):
            try:
                return datetime.fromtimestamp(ts).strftime("%H:%M:%S")
            except Exception:
                return str(ts)

        def make_ticks_visible(ts_array, min_x, max_x):
            visible_mask = (ts_array >= min_x) & (ts_array <= max_x)
            visible_times = ts_array[visible_mask]
            if len(visible_times) <= 1:
                return []
            step = max(1, len(visible_times) // 10)  # около 10 меток на оси
            tick_times = visible_times[::step]
            tick_labels = [timestamp_to_str(ts) for ts in tick_times]
            return list(zip(tick_times, tick_labels))


        # 9. Получаем текущие диапазоны для обеих осей
        bottom_x_range = self.bottom_plot.getViewBox().viewRange()[0]
        top_x_range = self.top_plot.getViewBox().viewRange()[0]

        current_x_min, current_x_max = bottom_x_range
        top_x_min, top_x_max = top_x_range

        # 10. Обновляем метки для нижней оси
        axis_bottom = self.bottom_plot.getPlotItem().getAxis('bottom')
        bottom_ticks = make_ticks_visible(np.array(times), current_x_min, current_x_max)
        axis_bottom.setTicks([bottom_ticks])

        # 11. Обновляем метки для верхней оси
        axis_top = self.top_plot.getPlotItem().getAxis('bottom')
        top_ticks = make_ticks_visible(np.array(times_top), top_x_min, top_x_max)
        axis_top.setTicks([top_ticks])

        # 12. Не задаем диапазон для top_plot, чтобы она могла управлять своей осью независимо
        # (Если активна, уберите или закомментируйте следующую строку)
        # self.top_plot.setXRange(top_x_min, top_x_max, padding=0)

        # 12. Названия осей
        self.top_plot.setLabel('left', 'Значения')
        self.top_plot.setLabel('bottom', 'Время')
        self.bottom_plot.setLabel('left', 'Значения')
        self.bottom_plot.setLabel('bottom', 'Время')

    def export_graph_to_word(self):
        try:
            with open(ACTIVE_PROFILE_FILE, 'r', encoding='utf-8') as f:
                profiles = json.load(f)  # предполагается, что файл содержит список словарей
        except Exception as e:
            QMessageBox.warning(self, "Ошибка", f"Не удалось загрузить common.json: {e}")
            return

        filename, _ = QFileDialog.getSaveFileName(self, "Сохранить файл Word", "", "Word Files (*.docx)")
        if not filename:
            return
        try:
            last_profile = profiles #1
            namber_of_protocol = last_profile.get('Номер протокола') #1
            DU_of_izdel = last_profile.get('ДУ Регулятора') #2
            ispolnenie_modul = last_profile.get('Исполнение модуля') #3
            type_of_regul = last_profile.get('Тип регулятора давления') #4
            zav_namber_redust = last_profile.get('Заводской № ред-го уст-ва') #5
            ispolnen_of_komand_ustroistvo = last_profile.get('Исполнение РУС-М') #6
            namber_of_kom_ustroistvo = last_profile.get('Заводской № РУС-М') #7
            namber_of_filtor = last_profile.get('Заводской № фильтра') #8
            name_of_zakazchick = last_profile.get('Имя Заказчика') #9
            space_of_ustanov = last_profile.get('Место Установки') #10
            p_vhod = last_profile.get('Входное Давление') #11
            p_vihod = last_profile.get('Выходное Давление') #12

            zav_namber_2_redust = last_profile.get('Заводской № 2-го редуцирующего устройства')
            zav_namber_2_rusM = last_profile.get('Заводской № 2-го РУС-М')


            cross_number = ''
            if DU_of_izdel == '04':
                cross_number = '25'
            elif DU_of_izdel == '01':
                cross_number = '50'
            elif DU_of_izdel == '02':
                cross_number = '150'
            elif DU_of_izdel == '03':
                cross_number = '80'
            elif DU_of_izdel == '05':
                cross_number = '125'
            elif DU_of_izdel == '06':
                cross_number = '100'


            # Захватываем изображение графика
            pixmap = self.bottom_plot.grab()

            # Создаем QBuffer для получения байтов
            buffer = QBuffer()
            buffer.open(QBuffer.ReadWrite)
            pixmap.save(buffer, 'PNG')
            byte_array = buffer.data()

            # Временный файл для вставки
            import os
            from docx.shared import Pt
            from docx.enum.text import WD_ALIGN_PARAGRAPH
            from docx.shared import Cm
            with tempfile.NamedTemporaryFile(delete=False, suffix='.png') as tmp_file:
                tmp_path = tmp_file.name
                # Записываем изображение во временный файл
                tmp_file.write(byte_array)

            if type_of_regul == 'РДП':
            # Создаем документ Word
                doc = Document()


                p_right = doc.add_paragraph()
                p_right.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                run_right = p_right.add_run("ООО НПП 'АГРЕГАТ'")
                run_right.font.size = Pt(14)
                run_right.bold = True
                # Перенос строки
                p1_right = doc.add_paragraph()
                p1_right.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                run_right1 = p1_right.add_run("Участок гидравлический и")
                run_right1.font.size = Pt(14)
                p2_right = doc.add_paragraph()
                p2_right.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                run_right1 = p2_right.add_run("пневматических испытаний")
                run_right1.font.size = Pt(14)

                doc.add_paragraph()

                # Центрированный заголовок "Протокол №..."
                p_center = doc.add_paragraph(f"ПРОТОКОЛ № П-{namber_of_protocol}")
                p_center.alignment = WD_ALIGN_PARAGRAPH.CENTER
                run_center = p_center.runs[0]
                run_center.font.size = Pt(14)
                run_center.bold = True
                current_datetime = datetime.now().strftime("%d-%m-%Y")
                p2_center = doc.add_paragraph(f"от {current_datetime} г.")
                p2_center.alignment = WD_ALIGN_PARAGRAPH.CENTER
                run_center2 = p2_center.runs[0]
                run_center2.font.size = Pt(14)

                # Новый параграф слева с текстом шрифта 13
                paragraph = doc.add_paragraph()

                part1 = "В соответствии с АГР 002.00.00.000 ПМ и ТУ 3742-042-78696801-2008 проведены испытания изделия "
                part2 = f"АГР0{DU_of_izdel}.00.00.000-{ispolnenie_modul} {type_of_regul}-{cross_number} зав. № П-{namber_of_protocol}"
                part3 = " комплектованного из следующих исполнительных и командных устройств:"
                p = doc.add_paragraph()
                p.add_run(part1)
                p.paragraph_format.first_line_indent = Cm(1.25)
                run_bold = p.add_run(part2)
                run_bold.bold = True
                p.add_run(part3)
                for run in p.runs:
                    run.font.size = Pt(13)

                paragraph2 = doc.add_paragraph()

                # Создаем первые две конструкции с нижним подчёркиванием
                paragraph2.add_run(f"АГР0{DU_of_izdel}.01.00.000-{ispolnenie_modul}").underline = True
                paragraph2.add_run(' ' * 7)
                paragraph2.add_run(f"Устройство редуцирующее РДП-{cross_number}").underline = True
                paragraph2.add_run(' ' * 8)
                paragraph2.add_run(f"Зав. № {namber_of_protocol}").underline = True
                for run in paragraph2.runs:
                    run.font.size = Pt(12)
                    run.bold = True

                # Добавляем перенос строки
                paragraph2.add_run("\n")

                paragraph3 = doc.add_paragraph()

                # Создаем первые две конструкции с нижним подчёркиванием
                paragraph3.add_run(f"АГР 006.00.00.000-{ispolnen_of_komand_ustroistvo}").underline = True
                paragraph3.add_run(' ' * 7)
                paragraph3.add_run("Усилитель-регулятор РУС-М").underline = True
                paragraph3.add_run(' ' * 22)
                paragraph3.add_run(f"Зав. № {namber_of_kom_ustroistvo}").underline = True
                for run in paragraph3.runs:
                    run.font.size = Pt(12)
                    run.bold = True

                # Добавляем перенос строки
                paragraph3.add_run("\n")

                paragraph4 = doc.add_paragraph()

                # Создаем первые две конструкции с нижним подчёркиванием
                paragraph4.add_run(f"АГР001.00.01.000").underline = True
                paragraph4.add_run(' ' * 14)
                paragraph4.add_run("Фильтр").underline = True
                paragraph4.add_run(' ' * 68)
                paragraph4.add_run(f"Зав. № {namber_of_filtor}").underline = True
                for run in paragraph4.runs:
                    run.font.size = Pt(12)
                    run.bold = True

                current_datetime = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                doc.add_heading("График", level=1)
                doc.add_paragraph(f"Дата: {current_datetime}")
                doc.add_paragraph(f'Имя Заказчика - {name_of_zakazchick}')
                doc.add_paragraph(f'Место установки - {space_of_ustanov}')
                doc.add_paragraph(f'Входное давление - {p_vhod}, Выходное давление - {p_vihod}')

                doc.add_paragraph()

            elif type_of_regul == 'МСР РДП':
                doc = Document()

                p_right = doc.add_paragraph()
                p_right.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                run_right = p_right.add_run("ООО НПП 'АГРЕГАТ'")
                run_right.font.size = Pt(14)
                run_right.bold = True
                # Перенос строки
                p1_right = doc.add_paragraph()
                p1_right.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                run_right1 = p1_right.add_run("Участок гидравлический и")
                run_right1.font.size = Pt(14)
                p2_right = doc.add_paragraph()
                p2_right.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                run_right1 = p2_right.add_run("пневматических испытаний")
                run_right1.font.size = Pt(14)

                doc.add_paragraph()

                # Центрированный заголовок "Протокол №..."
                p_center = doc.add_paragraph(f"ПРОТОКОЛ № П-{namber_of_protocol}")
                p_center.alignment = WD_ALIGN_PARAGRAPH.CENTER
                run_center = p_center.runs[0]
                run_center.font.size = Pt(14)
                run_center.bold = True
                current_datetime = datetime.now().strftime("%d-%m-%Y")
                p2_center = doc.add_paragraph(f"от {current_datetime} г.")
                p2_center.alignment = WD_ALIGN_PARAGRAPH.CENTER
                run_center2 = p2_center.runs[0]
                run_center2.font.size = Pt(14)

                # Новый параграф слева с текстом шрифта 13
                paragraph = doc.add_paragraph()

                part1 = "В соответствии с АГР 002.00.00.000 ПМ и ТУ 3742-042-78696801-2008 проведены испытания изделия "
                part2 = f"АГР0{DU_of_izdel}.00.00.000-{ispolnenie_modul} {type_of_regul}-{cross_number} зав. № П-{namber_of_protocol}"
                part3 = " комплектованного из следующих исполнительных и командных устройств:"
                p = doc.add_paragraph()
                p.add_run(part1)
                p.paragraph_format.first_line_indent = Cm(1.25)
                run_bold = p.add_run(part2)
                run_bold.bold = True
                p.add_run(part3)
                for run in p.runs:
                    run.font.size = Pt(13)

                paragraph2 = doc.add_paragraph()

                # Создаем первые две конструкции с нижним подчёркиванием
                paragraph2.add_run(f"АГР02{DU_of_izdel}.01.00.000-{ispolnenie_modul}").underline = True
                paragraph2.add_run(' ' * 5)
                paragraph2.add_run(f"Устройство редуцирующее РДП-{cross_number}").underline = True
                paragraph2.add_run(' ' * 8)
                paragraph2.add_run(f"Зав. № {zav_namber_redust}").underline = True
                for run in paragraph2.runs:
                    run.font.size = Pt(12)
                    run.bold = True

                # Добавляем перенос строки
                paragraph2.add_run("\n")

                paragraph3 = doc.add_paragraph()

                # Создаем первые две конструкции с нижним подчёркиванием
                paragraph3.add_run(f"АГР 006.00.00.000-{ispolnen_of_komand_ustroistvo}").underline = True
                paragraph3.add_run(' ' * 7)
                paragraph3.add_run("Усилитель-регулятор РУС-М").underline = True
                paragraph3.add_run(' ' * 24)
                paragraph3.add_run(f"Зав. № {namber_of_kom_ustroistvo}").underline = True
                for run in paragraph3.runs:
                    run.font.size = Pt(12)
                    run.bold = True

                # Добавляем перенос строки
                paragraph3.add_run("\n")

                paragraph5 = doc.add_paragraph()

                paragraph5.add_run(f'АГР0{DU_of_izdel}.01.00.000-{ispolnenie_modul}').underline = True
                paragraph5.add_run(' ' * 7)
                paragraph5.add_run(f'Устройство редуцирующее РДП - {cross_number}').underline = True
                paragraph5.add_run(' ' * 5)
                paragraph5.add_run(f'Зав. № {zav_namber_2_redust}').underline = True
                for run in paragraph5.runs:
                    run.font.size = Pt(12)
                    run.bold = True

                paragraph5.add_run('\n')

                paragraph6 = doc.add_paragraph()

                paragraph6.add_run(f'АГР006.00.00.00-{ispolnen_of_komand_ustroistvo}').underline = True
                paragraph6.add_run(' ' * 10)
                paragraph6.add_run(f'Усилитель-регулятор РУС-М').underline = True
                paragraph6.add_run(' ' * 24)
                paragraph6.add_run(f'Зав. № {zav_namber_2_rusM}').underline = True
                for run in paragraph6.runs:
                    run.font.size = Pt(12)
                    run.bold = True

                paragraph6.add_run('\n')

                paragraph7 = doc.add_paragraph()

                paragraph7.add_run(f'АГР02{DU_of_izdel}.01.00.003').underline = True
                paragraph7.add_run(' ' * 11)
                paragraph7.add_run(f'Катушка').underline = True
                paragraph7.add_run(' ' * 67)
                paragraph7.add_run(f'Зав. № Б/Н'). underline = True
                for run in paragraph7.runs:
                    run.font.size = Pt(12)
                    run.bold = True

                paragraph7.add_run('\n')

                paragraph4 = doc.add_paragraph()

                # Создаем первые две конструкции с нижним подчёркиванием
                paragraph4.add_run(f"АГР001.00.01.000").underline = True
                paragraph4.add_run(' ' * 14)
                paragraph4.add_run("Фильтр").underline = True
                paragraph4.add_run(' ' * 68)
                paragraph4.add_run(f"Зав. № {namber_of_filtor}").underline = True
                for run in paragraph4.runs:
                    run.font.size = Pt(12)
                    run.bold = True

                current_datetime = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                doc.add_heading("График", level=1)
                doc.add_paragraph(f"Дата: {current_datetime}")
                doc.add_paragraph(f'Имя Заказчика - {name_of_zakazchick}')
                doc.add_paragraph(f'Место установки - {space_of_ustanov}')
                doc.add_paragraph(f'Входное давление - {p_vhod}, Выходное давление - {p_vihod}')

                doc.add_paragraph()

            # Получаем размеры изображения через PIL
            from PIL import Image
            with Image.open(tmp_path) as img:
                img_width, img_height = img.size  # в пикселях

            # Размеры страницы A4 в пунктах (1 дюйм = 72 пункта)
            page_width_pt = 595
            page_height_pt = 842
            margin_pt = 72  # 1 дюйм

            max_width_pt = page_width_pt - 2 * margin_pt
            max_height_pt = page_height_pt - 2 * margin_pt

            # Рассчитываем масштаб
            img_aspect = img_width / img_height
            page_aspect = max_width_pt / max_height_pt

            if img_width > max_width_pt or img_height > max_height_pt:
                if img_aspect > page_aspect:
                    scale_ratio = max_width_pt / img_width
                else:
                    scale_ratio = max_height_pt / img_height
            else:
                scale_ratio = 1

            # Рассчитываем размеры в пунктах
            display_width_pt = int(img_width * scale_ratio)
            display_height_pt = int(img_height * scale_ratio)

            # Обратите внимание: в add_picture лучше передавать параметры в единицах,
            # поддерживаемых `python-docx` (Points, Inches и т.д.)
            # Тут используют Inches, так как ширина/высота в пунктах, а 1 дюйм=72 пункта
            from docx.shared import Inches, Pt

            # Переводим в Inches
            def pts_to_inches(pt):
                return pt / 72

            width_in = pts_to_inches(display_width_pt)
            height_in = pts_to_inches(display_height_pt)

            # Вставляем изображение
            doc.add_picture(tmp_path, width=Inches(width_in), height=Inches(height_in))

            from PyQt5.QtWidgets import QInputDialog

            user_text, ok = QInputDialog.getMultiLineText(self, "Введите Комментарий",
                                                          "Введите комментарий для вставки в документ:")
            if ok and user_text.strip():
                doc.add_heading("Комментарий от испытывающего", level=2)
                doc.add_paragraph(user_text)

            # Сохраняем документ
            doc.save(filename)

            # Удаляем временный файл
            os.remove(tmp_path)

            QMessageBox.information(self, "Успех", "График успешно экспортирован в Word.")
            self.log_action("Успешный экспорт графика в Word-документ", context="MenuBar", session_key=self.current_session_id)

        except Exception as e:
            QMessageBox.warning(self, "Ошибка", f"Произошла ошибка при экспорте: {e}")
            self.log_action("Ошибка при экспорте графика в Word-документ", context="MenuBar", session_key=self.current_session_id)

    def export_data_to_excel(self):
        """
        Экспорт данных из JSON файла (список объектов) в Excel.
        """
        try:
            # Загружаем данные
            with open(COMMON_FILE_PATH, 'r', encoding='utf-8') as f:
                data = json.load(f)  # список словарей

            # Запрашиваем путь для сохранения Excel
            filename, _ = QFileDialog.getSaveFileName(self, "Сохранить в Excel", "", "Excel Files (*.xlsx)")
            if not filename:
                return

            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Данные"

            # Заголовки
            ws.append(["Время", "Входное давление", "Давление между регуляторами", "Команда 1", "Выходное давление", "Выходное давление 2"])

            # Заполняем данными
            for item in data:
                time_str = item['time']  # ISO формат, можно оставить как есть
                values = item['value']
                # Предполагается, что values содержит 3 элемента
                v1 = values[0]
                v2 = values[1]
                v3 = values[2]
                v4 = values[3]
                v5 = values[4]
                ws.append([time_str, v1, v2, v3, v4, v5])

            wb.save(filename)
            QMessageBox.information(self, "Успех", "Данные успешно экспортированы в Excel.")
            self.log_action("Успешный экспорт данных в Excel", context="MenuBar", session_key=self.current_session_id)

        except Exception as e:
            QMessageBox.warning(self, "Ошибка", f"Ошибка при экспорте: {e}")
            self.log_action("Ошибка экспорта данных в Excel", context="MenuBar", session_key=self.current_session_id)

    def parse_time_cell(self, time_cell):
        dt = None
        if isinstance(time_cell, datetime):
            dt = time_cell
        elif isinstance(time_cell, (int, float)):
            # Excel serial date
            dt = datetime(1899, 12, 30) + timedelta(days=float(time_cell))
        elif isinstance(time_cell, str):
            try:
                # Пробуем распарсить ISO формат
                dt = datetime.fromisoformat(time_cell)
            except ValueError:
                # Можно добавить другие форматы, если потребуется
                pass
        return dt

    def import_data_from_excel(self, session_id=None):
        common_file_path = os.path.join(BASE_PATH, 'common.json')
        filename, _ = QFileDialog.getOpenFileName(
            self, "Выберите Excel-файл для импорта", "", "Excel Files (*.xlsx *.xls)"
        )
        if not filename:
            return
        if session_id is None:
            session_id = str(uuid.uuid4())  # сгенерировать новый если не задан

        try:
            wb = load_workbook(filename, read_only=True, data_only=True)
        except Exception as e:
            self.log_action(f"Ошибка открытия Excel во время импорта: {e}", context="MenuBar", session_key=self.current_session_id)
            return

        sheet = wb.active
        data_out = []

        for row in sheet.iter_rows(min_row=2, values_only=True):
            time_cell = row[0]
            dt = self.parse_time_cell(time_cell)
            if dt is None:
                self.log_action(f"Не удалось распознать время в строке при импорте Excel: {row}", context="MenuBar", session_key=self.current_session_id)
                continue

            try:
                v1 = float(row[1]) if row[1] is not None else 0
                v2 = float(row[2]) if row[2] is not None else 0
                v3 = float(row[3]) if row[3] is not None else 0
                v4 = float(row[4]) if row[4] is not None else 0
                v5 = float(row[5]) if row[5] is not None else 0
            except Exception:
                v1 = v2 = v3 = v4 = v5 = 0

            data_out.append({
                "time": dt.isoformat(),
                "value": [v1, v2, v3, v4, v5],
                "session_id": session_id
            })

        wb.close()

        # Запись в common.json
        try:
            with open(common_file_path, 'w', encoding='utf-8') as f:
                json.dump(data_out, f, ensure_ascii=False, indent=4)
            self.log_action(f"Записано {len(data_out)} строк в {common_file_path}", context="MenuBar",
                            session_key=self.current_session_id)
        except Exception as e:
            self.log_action(f"Ошибка записи файла: {e}", context="MenuBar",
                            session_key=self.current_session_id)

    def closeEvent(self, event):
        self.log_action("Обработка закрытия главного окна", context="MenuBar",
                        session_key=self.current_session_id)
        if self.insert_thread and self.insert_thread.isRunning():
            self.insert_thread.stop()
            self.insert_thread.wait()
        app.quit()
        event.accept()

# --- Global variables and flags ---
# Объявляем переменные, которые будут инициализированы в __main_

if __name__ == "__main__":
    initialize_app_files()
    app = QApplication(sys.argv)

    # --- Настройка иконок ---
    icon_path = 'C:\\Users\\wwwde\\PyCharmMiscProject\\.venv\\График\\final_app.ico'
    if os.path.exists(icon_path):
        app.setWindowIcon(QIcon(icon_path))
    else:
        print(f"Icon not found at: {icon_path}")

    # --- Создание экземпляров ---
    main_window_instance = MainWindow()
    main_window_instance.hide() # Изначально скрываем MainWindow

    application_logic_instance = Application(main_window_instance, app)

    # --- Соединение сигналов ---
    # 1. При успешном завершении Application -> показать MainWindow
    application_logic_instance.data_collected.connect(main_window_instance.show)
    print("Соединение: data_collected -> main_window_instance.show_and_stay")

    # 2. При любом закрытии Application (успешном или досрочном) -> показать MainWindow
    application_logic_instance.application_closed.connect(main_window_instance.show)
    print("Соединение: application_closed -> main_window_instance.show_and_stay")

    application_logic_instance.show() # Показываем UI Application
    sys.exit(app.exec_())