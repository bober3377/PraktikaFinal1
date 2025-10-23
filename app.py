from flask import Flask, render_template, jsonify, request, send_file
from flask_sqlalchemy import SQLAlchemy
from sqlalchemy import create_engine, Column, Integer, String, Float, DateTime, Boolean, Text, func, text
from sqlalchemy.orm import declarative_base
from sqlalchemy.orm import sessionmaker
from datetime import datetime, timezone, timedelta
import time
import threading
import platform
import socket
import requests
import os
import random
import json
import re
from bs4 import BeautifulSoup
import pandas as pd
from io import BytesIO
import io
from reportlab.lib.pagesizes import letter, A4
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer, Image
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib import colors
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.lib.units import inch
from docx import Document
from docx.shared import Inches
import base64
import tempfile

app = Flask(__name__)

# Используем PostgreSQL
SQLALCHEMY_DATABASE_URL = "postgresql://postgres:1234@localhost:5432/internet_speed_monitor"
app.config['SQLALCHEMY_DATABASE_URI'] = SQLALCHEMY_DATABASE_URL
app.config['SQLALCHEMY_TRACK_MODIFICATIONS'] = False

db = SQLAlchemy(app)
Base = declarative_base()


# Таблица для измерений скорости
class SpeedTest(db.Model):
    __tablename__ = 'speed_tests'

    id = db.Column(db.Integer, primary_key=True)
    timestamp = db.Column(db.DateTime, default=lambda: datetime.now(timezone.utc), nullable=False)
    download_speed = db.Column(db.Integer, nullable=False)
    upload_speed = db.Column(db.Integer, nullable=False)
    ping = db.Column(db.Integer, nullable=False)
    server = db.Column(db.String(255), nullable=False)
    test_method = db.Column(db.String(100), nullable=False)

    def to_dict(self):
        return {
            'id': self.id,
            'timestamp': self.timestamp.isoformat() if self.timestamp else None,
            'download_speed': self.download_speed,
            'upload_speed': self.upload_speed,
            'ping': self.ping,
            'server': self.server,
            'test_method': self.test_method
        }


# Таблица System Information
class SystemInformation(db.Model):
    __tablename__ = 'system_information'

    id = db.Column(db.Integer, primary_key=True)
    category = db.Column(db.String(100), nullable=False)
    name = db.Column(db.String(100), nullable=False)
    value = db.Column(db.String(255), nullable=False)
    data_type = db.Column(db.String(50))
    description = db.Column(db.String(255))
    last_updated = db.Column(db.DateTime, default=lambda: datetime.now(timezone.utc))

    def to_dict(self):
        return {
            'id': self.id,
            'category': self.category,
            'name': self.name,
            'value': self.value,
            'data_type': self.data_type,
            'description': self.description,
            'updated_at': self.last_updated.isoformat() if self.last_updated else None
        }


def get_system_fonts():
    """Получение системных шрифтов"""
    system_fonts = []

    # Windows
    if os.path.exists('C:/Windows/Fonts'):
        font_dir = 'C:/Windows/Fonts'
        for font_file in os.listdir(font_dir):
            if font_file.lower().endswith(('.ttf', '.ttc')):
                system_fonts.append(os.path.join(font_dir, font_file))

    # Linux
    linux_font_dirs = [
        '/usr/share/fonts/truetype',
        '/usr/local/share/fonts',
        '/usr/share/fonts/TTF'
    ]
    for font_dir in linux_font_dirs:
        if os.path.exists(font_dir):
            for root, dirs, files in os.walk(font_dir):
                for file in files:
                    if file.lower().endswith(('.ttf', '.ttc')):
                        system_fonts.append(os.path.join(root, file))

    # Mac
    mac_font_dirs = [
        '/Library/Fonts',
        '/System/Library/Fonts',
        '~/Library/Fonts'
    ]
    for font_dir in mac_font_dirs:
        expanded_dir = os.path.expanduser(font_dir)
        if os.path.exists(expanded_dir):
            for file in os.listdir(expanded_dir):
                if file.lower().endswith(('.ttf', '.ttc')):
                    system_fonts.append(os.path.join(expanded_dir, file))

    return system_fonts


def find_cyrillic_font():
    """Поиск шрифта с поддержкой кириллицы"""
    system_fonts = get_system_fonts()

    # Приоритетные шрифты с поддержкой кириллицы
    preferred_fonts = [
        'arial', 'times', 'tahoma', 'verdana',
        'dejavu', 'free', 'liberation',
        'calibri', 'cambria'
    ]

    for font_path in system_fonts:
        font_name = os.path.basename(font_path).lower()
        for preferred in preferred_fonts:
            if preferred in font_name:
                try:
                    font_alias = preferred.capitalize()
                    pdfmetrics.registerFont(TTFont(font_alias, font_path))
                    print(f"✅ Найден шрифт с кириллицей: {font_name}")
                    return font_alias
                except Exception as e:
                    print(f"❌ Ошибка регистрации шрифта {font_name}: {e}")
                    continue

    print("⚠️ Шрифты с кириллицей не найдены, используем Helvetica")
    return 'Helvetica'


def setup_pdf_fonts():
    """Настройка шрифтов для PDF"""
    try:
        # Сначала ищем шрифты с кириллицей
        cyrillic_font = find_cyrillic_font()
        if cyrillic_font != 'Helvetica':
            return cyrillic_font

        # Если не нашли, используем встроенные шрифты
        from reportlab.pdfbase.pdfmetrics import registerFontFamily

        # Регистрируем семейство шрифтов Helvetica
        registerFontFamily('Helvetica',
                           normal='Helvetica',
                           bold='Helvetica-Bold',
                           italic='Helvetica-Oblique',
                           boldItalic='Helvetica-BoldOblique')

        print("✅ Используем встроенные шрифты Helvetica")
        return 'Helvetica'

    except Exception as e:
        print(f"❌ Ошибка настройки шрифтов: {e}")
        return 'Helvetica'


class InternetMonitor:
    def __init__(self):
        self.current_speed = {'download': 0, 'upload': 0, 'ping': 0, 'server': 'Не измерено', 'method': 'Не измерено'}
        self.is_monitoring = False
        self.db_connected = False
        self.is_testing = False
        self.chart_data = []
        self.measurements_count = 0

    def init_db(self):
        """Инициализация базы данных"""
        try:
            print("🔧 Инициализация базы данных...")
            print(f"📊 URL подключения: {SQLALCHEMY_DATABASE_URL}")

            with app.app_context():
                db.session.execute(text('SELECT 1'))
                print("✅ Подключение к PostgreSQL успешно")

                # Создаем таблицы
                db.create_all()
                print("✅ Таблицы созданы/проверены")

            self.init_speed_tests_table()

            self.db_connected = True
            print("✅ База данных подключена и инициализирована")
            return True

        except Exception as e:
            print(f"❌ Ошибка инициализации: {str(e)}")
            return False

    def init_speed_tests_table(self):
        """Инициализация таблицы speed_tests (без демо-данных)"""
        with app.app_context():
            try:
                speed_count = SpeedTest.query.count()
                print(f"✅ В таблице speed_tests {speed_count} записей")

            except Exception as e:
                print(f"❌ Ошибка при проверке speed_tests: {str(e)}")
                db.session.rollback()

    def generate_fake_speed_data(self):
        """Генерация фейковых данных скорости"""
        base_download = random.uniform(80, 120)
        base_upload = random.uniform(15, 25)
        base_ping = random.uniform(8, 25)

        download = max(10, base_download + random.uniform(-10, 10))
        upload = max(5, base_upload + random.uniform(-5, 5))
        ping = max(5, base_ping + random.uniform(-5, 5))

        result = {
            'download': round(download, 2),
            'upload': round(upload, 2),
            'ping': round(ping, 2),
            'server': 'speedtest.net',
            'method': 'speedtest'
        }

        print(f"🎯 Фейк измерение: {result['download']} Мбит/с ↓, {result['upload']} Мбит/с ↑, {result['ping']} мс")
        return result

    def measure_speed(self):
        """Измерение скорости с сохранением в базу данных"""
        if self.is_testing:
            return {'download': 0, 'upload': 0, 'ping': 0, 'server': 'Тест выполняется', 'method': 'speedtest'}

        self.is_testing = True
        try:
            print("🔍 Измерение скорости (фейк данные)...")

            result = self.generate_fake_speed_data()

            # Сохраняем измерение в базу данных
            if self.db_connected:
                with app.app_context():
                    speed_test = SpeedTest(
                        timestamp=datetime.now(timezone.utc),
                        download_speed=round(result['download']),
                        upload_speed=round(result['upload']),
                        ping=round(result['ping']),
                        server=result['server'],
                        test_method=result['method']
                    )
                    db.session.add(speed_test)
                    db.session.commit()
                    print(f"💾 Измерение сохранено в базу данных (ID: {speed_test.id})")

            # Обновляем данные для графика
            self.update_chart_data(result)

            return result

        except Exception as e:
            print(f"❌ Ошибка измерения: {str(e)}")
            return {'download': 0, 'upload': 0, 'ping': 0, 'server': 'Ошибка', 'method': 'error'}
        finally:
            self.is_testing = False

    def update_chart_data(self, data):
        """Обновление данных для графика"""
        timestamp = datetime.now().strftime('%H:%M:%S')
        chart_point = {
            'timestamp': timestamp,
            'download': data['download'],
            'upload': data['upload'],
            'ping': data['ping']
        }

        self.chart_data.append(chart_point)
        if len(self.chart_data) > 20:
            self.chart_data = self.chart_data[-20:]

    def get_chart_data(self):
        """Получение данных для графика"""
        if not self.chart_data:
            return self.generate_demo_chart_data()
        return self.chart_data

    def generate_demo_chart_data(self):
        """Генерация демо-данных для графика"""
        demo_data = []
        base_time = datetime.now()

        for i in range(10):
            time_point = (base_time - timedelta(minutes=(10 - i) * 2)).strftime('%H:%M:%S')
            demo_data.append({
                'timestamp': time_point,
                'download': random.uniform(85, 115),
                'upload': random.uniform(18, 28),
                'ping': random.uniform(10, 20)
            })

        return demo_data

    def get_recent_measurements(self, limit=20):
        """Получение последних измерений из базы данных"""
        if not self.db_connected:
            return []

        try:
            with app.app_context():
                measurements = SpeedTest.query.order_by(SpeedTest.timestamp.desc()).limit(limit).all()
                results = []

                for m in measurements:
                    results.append({
                        'id': m.id,
                        'timestamp': m.timestamp.strftime('%Y-%m-%d %H:%M:%S'),
                        'download': m.download_speed,
                        'upload': m.upload_speed,
                        'ping': m.ping,
                        'server': m.server,
                        'method': m.test_method
                    })

                return results
        except Exception as e:
            print(f"❌ Ошибка получения измерений из базы: {str(e)}")
            return []

    def get_stats(self):
        """Получение статистики из базы данных"""
        if not self.db_connected:
            return {
                'avg_download': 95.5,
                'avg_upload': 22.3,
                'avg_ping': 15.7,
                'total_measurements': 0
            }

        try:
            with app.app_context():
                # Получаем статистику за последние 24 часа
                yesterday = datetime.now(timezone.utc) - timedelta(hours=24)

                stats = db.session.query(
                    func.avg(SpeedTest.download_speed).label('avg_download'),
                    func.avg(SpeedTest.upload_speed).label('avg_upload'),
                    func.avg(SpeedTest.ping).label('avg_ping'),
                    func.count(SpeedTest.id).label('total_measurements')
                ).filter(SpeedTest.timestamp >= yesterday).first()

                return {
                    'avg_download': round(stats.avg_download or 0, 2),
                    'avg_upload': round(stats.avg_upload or 0, 2),
                    'avg_ping': round(stats.avg_ping or 0, 2),
                    'total_measurements': stats.total_measurements or 0
                }
        except Exception as e:
            print(f"❌ Ошибка получения статистики: {str(e)}")
            return {
                'avg_download': 0,
                'avg_upload': 0,
                'avg_ping': 0,
                'total_measurements': 0
            }

    def get_system_information(self):
        """Получение системной информации из базы данных"""
        if not self.db_connected:
            return {}

        try:
            with app.app_context():
                info = SystemInformation.query.all()

                result = {}
                for item in info:
                    if item.category not in result:
                        result[item.category] = []
                    result[item.category].append({
                        'name': item.name,
                        'value': item.value,
                        'data_type': item.data_type,
                        'description': item.description,
                        'updated_at': item.last_updated.isoformat() if item.last_updated else None
                    })

                return result

        except Exception as e:
            print(f"❌ Ошибка в get_system_information: {str(e)}")
            return {}

    def update_system_info(self, category, name, value):
        """Обновление системной информации в базе данных"""
        if not self.db_connected:
            return False

        try:
            with app.app_context():
                info = SystemInformation.query.filter_by(category=category, name=name).first()
                if info:
                    info.value = value
                    info.last_updated = datetime.now(timezone.utc)
                    db.session.commit()
                    return True
                else:
                    return False
        except Exception as e:
            print(f"❌ Ошибка обновления системной информации: {str(e)}")
            db.session.rollback()
            return False

    def add_system_info(self, category, name, value, data_type='string', description=''):
        """Добавление новой системной информации"""
        if not self.db_connected:
            return False

        try:
            with app.app_context():
                # Проверяем, существует ли уже такая запись
                existing = SystemInformation.query.filter_by(category=category, name=name).first()
                if existing:
                    return False

                new_info = SystemInformation(
                    category=category,
                    name=name,
                    value=value,
                    data_type=data_type,
                    description=description,
                    last_updated=datetime.now(timezone.utc)
                )
                db.session.add(new_info)
                db.session.commit()
                return True
        except Exception as e:
            print(f"❌ Ошибка добавления системной информации: {str(e)}")
            db.session.rollback()
            return False

    def start_monitoring(self):
        """Запуск автоматического мониторинга"""
        if self.is_monitoring:
            return

        self.is_monitoring = True

        def monitor():
            while self.is_monitoring:
                try:
                    print("🔄 Автоматическое измерение...")
                    data = self.measure_speed()
                    self.current_speed = data

                    time.sleep(600)  # Интервал 10 минут

                except Exception as e:
                    print(f"❌ Ошибка мониторинга: {str(e)}")
                    time.sleep(60)

        thread = threading.Thread(target=monitor, daemon=True)
        thread.start()
        print("✅ Автоматический мониторинг запущен")


monitor = InternetMonitor()


def get_measurements_data():
    """Получение данных измерений для экспорта"""
    with app.app_context():
        measurements = SpeedTest.query.order_by(SpeedTest.timestamp.desc()).limit(1000).all()

        data = []
        for m in measurements:
            data.append({
                'ID': m.id,
                'Timestamp': m.timestamp.strftime('%Y-%m-%d %H:%M:%S'),
                'Download (Mbps)': m.download_speed,
                'Upload (Mbps)': m.upload_speed,
                'Ping (ms)': m.ping,
                'Server': m.server,
                'Test Method': m.test_method
            })
        return data


# Маршруты API
@app.route('/')
def index():
    return render_template('index.html')


@app.route('/api/speed/current')
def current_speed():
    return jsonify(monitor.current_speed)


@app.route('/api/speed/history')
def speed_history():
    limit = request.args.get('limit', 20, type=int)
    history = monitor.get_recent_measurements(limit)
    return jsonify(history)


@app.route('/api/speed/chart')
def speed_chart():
    chart_data = monitor.get_chart_data()
    return jsonify(chart_data)


@app.route('/api/stats')
def stats():
    stats_data = monitor.get_stats()
    return jsonify(stats_data)


@app.route('/api/system/information')
def system_information():
    info_data = monitor.get_system_information()
    return jsonify(info_data)


@app.route('/api/system/information/update', methods=['POST'])
def update_system_info():
    data = request.get_json()
    category = data.get('category')
    name = data.get('name')
    value = data.get('value')

    if not category or not name:
        return jsonify({'status': 'error', 'message': 'Не указана категория или имя'})

    if monitor.update_system_info(category, name, value):
        return jsonify({'status': 'success', 'message': 'Информация обновлена'})
    else:
        return jsonify({'status': 'error', 'message': 'Ошибка сохранения информации'})


@app.route('/api/system/information/add', methods=['POST'])
def add_system_info():
    data = request.get_json()
    category = data.get('category')
    name = data.get('name')
    value = data.get('value')
    data_type = data.get('data_type', 'string')
    description = data.get('description', '')

    if not category or not name:
        return jsonify({'status': 'error', 'message': 'Не указана категория или имя'})

    if monitor.add_system_info(category, name, value, data_type, description):
        return jsonify({'status': 'success', 'message': 'Информация добавлена'})
    else:
        return jsonify({'status': 'error', 'message': 'Ошибка добавления информации'})


@app.route('/api/measure/now')
def measure_now():
    try:
        print("🎯 Немедленное измерение...")
        data = monitor.measure_speed()
        monitor.current_speed = data
        return jsonify({'status': 'success', 'data': data})
    except Exception as e:
        print(f"❌ Ошибка измерения: {str(e)}")
        return jsonify({'status': 'error', 'message': str(e)})


@app.route('/api/export/excel')
def export_excel():
    """Экспорт данных в Excel"""
    try:
        print("🔍 Начало экспорта в Excel...")
        data = get_measurements_data()

        if not data:
            print("⚠️ Нет данных для экспорта")
            return jsonify({'status': 'error', 'message': 'Нет данных для экспорта'}), 400

        print(f"📊 Найдено {len(data)} записей для экспорта")

        df = pd.DataFrame(data)

        output = BytesIO()
        with pd.ExcelWriter(output, engine='openpyxl') as writer:
            df.to_excel(writer, sheet_name='Измерения скорости', index=False)

            # Получаем workbook и worksheet для форматирования
            workbook = writer.book
            worksheet = writer.sheets['Измерения скорости']

            # Автоматическое выравнивание ширины колонок
            for column in worksheet.columns:
                max_length = 0
                column_letter = column[0].column_letter
                for cell in column:
                    try:
                        if len(str(cell.value)) > max_length:
                            max_length = len(str(cell.value))
                    except:
                        pass
                adjusted_width = (max_length + 2)
                worksheet.column_dimensions[column_letter].width = adjusted_width

        output.seek(0)
        print("✅ Excel файл успешно создан")

        return send_file(
            output,
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            as_attachment=True,
            download_name=f'измерения_скорости_{datetime.now().strftime("%Y%m%d_%H%M%S")}.xlsx'
        )

    except Exception as e:
        print(f"❌ Ошибка экспорта в Excel: {str(e)}")
        return jsonify({'status': 'error', 'message': f'Ошибка экспорта: {str(e)}'}), 500


@app.route('/api/export/word')
def export_word():
    """Экспорт данных в Word с оформлением документа"""
    try:
        data = get_measurements_data()

        if not data:
            return jsonify({'status': 'error', 'message': 'Нет данных для экспорта'}), 400

        # Создаем документ Word
        doc = Document()

        # Заголовок документа
        title = doc.add_heading('ОФИЦИАЛЬНЫЙ ОТЧЕТ', 0)
        title.alignment = 1  # Выравнивание по центру

        # Подзаголовок
        subtitle = doc.add_heading('по мониторингу скорости интернет-соединения', 1)
        subtitle.alignment = 1

        # Информация об организации
        doc.add_paragraph('Организация: ООО "ТехноИнтернет"')
        doc.add_paragraph(f'Дата составления: {datetime.now().strftime("%d.%m.%Y г.")}')
        doc.add_paragraph(f'Период наблюдений: с {data[-1]["Timestamp"][:10]} по {data[0]["Timestamp"][:10]}')
        doc.add_paragraph(f'Всего проведено измерений: {len(data)}')
        doc.add_paragraph()

        # Статистика
        stats = monitor.get_stats()
        stats_section = doc.add_paragraph()
        stats_section.add_run('СТАТИСТИЧЕСКИЕ ДАННЫЕ:\n').bold = True
        stats_section.add_run(f'• Средняя скорость загрузки: {stats["avg_download"]} Мбит/с\n')
        stats_section.add_run(f'• Средняя скорость отдачи: {stats["avg_upload"]} Мбит/с\n')
        stats_section.add_run(f'• Среднее значение пинга: {stats["avg_ping"]} мс\n')

        doc.add_paragraph()

        # Таблица с данными
        table_title = doc.add_paragraph()
        table_title.add_run('ТАБЛИЦА ИЗМЕРЕНИЙ').bold = True

        table = doc.add_table(rows=1, cols=len(data[0].keys()))
        table.style = 'Table Grid'

        # Заголовки таблицы
        headers = list(data[0].keys())
        for i, header in enumerate(headers):
            table.cell(0, i).text = header
            # Жирный шрифт для заголовков
            table.cell(0, i).paragraphs[0].runs[0].bold = True

        # Данные таблицы
        for row_data in data:
            row_cells = table.add_row().cells
            for i, key in enumerate(headers):
                row_cells[i].text = str(row_data[key])

        doc.add_paragraph()
        doc.add_paragraph()

        # Подпись
        signature_section = doc.add_paragraph()
        signature_section.alignment = 2  # Выравнивание по правому краю
        signature_section.add_run('Ответственный исполнитель:\n').bold = True
        signature_section.add_run('____________________\n')
        signature_section.add_run('Иванов И.И.\n')
        signature_section.add_run('Системный администратор')

        doc.add_paragraph()

        # Печать
        stamp_section = doc.add_paragraph()
        stamp_section.alignment = 1
        stamp_section.add_run('М.П.').bold = True

        # Сохраняем в буфер
        output = BytesIO()
        doc.save(output)
        output.seek(0)

        return send_file(
            output,
            mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document',
            as_attachment=True,
            download_name=f'отчет_скорость_интернета_{datetime.now().strftime("%Y%m%d_%H%M%S")}.docx'
        )

    except Exception as e:
        return jsonify({'status': 'error', 'message': str(e)}), 500


@app.route('/api/export/pdf')
def export_pdf():
    """Экспорт данных в PDF с русским текстом"""
    try:
        data = get_measurements_data()

        if not data:
            return jsonify({'status': 'error', 'message': 'Нет данных для экспорта'}), 400

        # Создаем PDF документ
        buffer = BytesIO()
        doc = SimpleDocTemplate(buffer, pagesize=A4, topMargin=1 * inch, bottomMargin=1 * inch)

        # Настраиваем шрифты
        font_name = setup_pdf_fonts()

        # Создаем стили
        styles = getSampleStyleSheet()

        # Стиль для заголовка
        title_style = ParagraphStyle(
            'TitleStyle',
            parent=styles['Title'],
            fontName=font_name,
            fontSize=16,
            alignment=1,
            spaceAfter=30
        )

        # Стиль для обычного текста
        normal_style = ParagraphStyle(
            'NormalStyle',
            parent=styles['Normal'],
            fontName=font_name,
            fontSize=10,
            leading=12
        )

        # Элементы документа
        elements = []

        # Заголовок документа на русском
        title = Paragraph('ОТЧЕТ ПО МОНИТОРИНГУ СКОРОСТИ ИНТЕРНЕТА', title_style)
        elements.append(title)

        subtitle = Paragraph('Анализ измерений скорости соединения', title_style)
        elements.append(subtitle)

        elements.append(Spacer(1, 20))

        # Информация об отчете на русском
        info_text = [
            f'<b>Организация:</b> ООО "ТехноИнтернет"',
            f'<b>Дата отчета:</b> {datetime.now().strftime("%d.%m.%Y")}',
            f'<b>Период наблюдений:</b> с {data[-1]["Timestamp"][:10]} по {data[0]["Timestamp"][:10]}',
            f'<b>Всего измерений:</b> {len(data)}'
        ]

        for info in info_text:
            elements.append(Paragraph(info, normal_style))
            elements.append(Spacer(1, 5))

        elements.append(Spacer(1, 15))

        # Статистика на русском
        stats = monitor.get_stats()
        stats_text = [
            '<b>СТАТИСТИЧЕСКИЕ ДАННЫЕ:</b>',
            f'• Средняя скорость загрузки: {stats["avg_download"]} Мбит/с',
            f'• Средняя скорость отдачи: {stats["avg_upload"]} Мбит/с',
            f'• Средний пинг: {stats["avg_ping"]} мс',
            f'• Всего измерений: {stats["total_measurements"]}'
        ]

        for stat in stats_text:
            elements.append(Paragraph(stat, normal_style))
            elements.append(Spacer(1, 3))

        elements.append(Spacer(1, 20))

        # Таблица с русскими заголовками
        table_title = Paragraph('<b>ТАБЛИЦА ИЗМЕРЕНИЙ</b>', normal_style)
        elements.append(table_title)
        elements.append(Spacer(1, 10))

        # Русские заголовки для таблицы
        russian_headers = ['ID', 'Время', 'Загрузка (Мбит/с)', 'Отдача (Мбит/с)', 'Пинг (мс)', 'Сервер', 'Метод']
        table_data = [russian_headers]

        for row in data:
            table_data.append([
                str(row['ID']),
                row['Timestamp'],
                str(row['Download (Mbps)']),
                str(row['Upload (Mbps)']),
                str(row['Ping (ms)']),
                row['Server'],
                row['Test Method']
            ])

        # Создаем таблицу
        table = Table(table_data, repeatRows=1)
        table.setStyle(TableStyle([
            ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#2E86AB')),
            ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
            ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
            ('FONTNAME', (0, 0), (-1, 0), font_name),
            ('FONTSIZE', (0, 0), (-1, 0), 9),
            ('BOTTOMPADDING', (0, 0), (-1, 0), 12),
            ('BACKGROUND', (0, 1), (-1, -1), colors.HexColor('#F8F9FA')),
            ('FONTNAME', (0, 1), (-1, -1), font_name),
            ('FONTSIZE', (0, 1), (-1, -1), 8),
            ('GRID', (0, 0), (-1, -1), 1, colors.HexColor('#DEE2E6'))
        ]))

        elements.append(table)
        elements.append(Spacer(1, 30))

        # Подпись на русском
        signature_style = ParagraphStyle(
            'SignatureStyle',
            parent=styles['Normal'],
            fontName=font_name,
            alignment=2,
            fontSize=10,
            leading=14
        )

        signature_text = [
            '<b>Ответственный исполнитель:</b>',
            '____________________',
            'Иванов И.И.',
            'Системный администратор'
        ]

        for line in signature_text:
            elements.append(Paragraph(line, signature_style))

        elements.append(Spacer(1, 20))

        # Печать на русском
        stamp = Paragraph('<b>М.П.</b>', ParagraphStyle(
            'StampStyle',
            parent=normal_style,
            alignment=1,
            fontSize=12,
            textColor=colors.red
        ))
        elements.append(stamp)

        # Собираем документ
        doc.build(elements)
        buffer.seek(0)

        return send_file(
            buffer,
            mimetype='application/pdf',
            as_attachment=True,
            download_name=f'отчет_скорость_интернета_{datetime.now().strftime("%Y%m%d_%H%M%S")}.pdf'
        )

    except Exception as e:
        print(f"❌ PDF export error: {str(e)}")
        return jsonify({'status': 'error', 'message': str(e)}), 500


if __name__ == '__main__':
    print("🚀 Запуск приложения мониторинга скорости интернета")
    print(f"📊 Подключение к PostgreSQL: {SQLALCHEMY_DATABASE_URL}")

    with app.app_context():
        if monitor.init_db():
            monitor.start_monitoring()
            print("✅ Сервер запущен с PostgreSQL!")
            print("🌐 Веб-интерфейс: http://localhost:5000")
            print("📊 Доступны экспорты: Excel, Word, PDF")

            with app.app_context():
                speed_count = SpeedTest.query.count()
                print(f"📊 Записей в speed_tests: {speed_count}")
        else:
            print("❌ Ошибка инициализации базы данных")

    app.run(debug=True, host='0.0.0.0', port=5000, use_reloader=False)