import os
import time
import logging
import pandas as pd
from pathlib import Path
from docx import Document
from docx.shared import Pt
from tkinter import messagebox
from builtins import Exception, PermissionError
from watchdog.observers import Observer
from watchdog.events import FileSystemEventHandler

def _verification(path):
    is_file = path.is_file()
    is_csv = path.suffix == '.csv'
    is_primary = '_2' not in path.stem

    if is_file and is_csv and is_primary and Main._is_file_loaded(Main, path):
        Main._reporting(Main, path.stem, Main._processing(Main, pd.read_csv(path, skiprows=[0,2], index_col=0)))

class Main(FileSystemEventHandler):
    def on_created(self, event): 
        _verification(Path(event.src_path))

    def _reporting(self, name, processed_data):
        if '_1' in name:
            name = f'{name.split("_1")[0]}.docx'
        else:
            name = f'{name}.docx'

        try:
            report = None
            report_path = None

            for index in Path(REPORTS_DIRECTORY).rglob('*.docx'):
                if name == index.name:
                    report_path = index.resolve()
                    report = Document(report_path)

            for table in report.tables:
                for row in table.rows:
                    for cell in row.cells:
                        for paragraph in cell.paragraphs:
                            text = paragraph.text.strip()

                            if text in processed_data:
                                paragraph.text = str(processed_data[text])
                                
                                for run in paragraph.runs:
                                    run.font.name = FONT
                                    run.font.size = Pt(11)
                            elif '+' in text:
                                paragraph.text = ''            

            report.save(report_path)
            logging.info(f'saved the data to {report_path}.')
        except Exception:
            messagebox.showinfo("Note", f"a report with the name of {name} was not found")

    def _processing(self, data):    
        key_map = {
            'Initial area at Area reduction': '+AREA',
            'Area': '+AREA',
            'Force at Yield (Offset 0.2 %)': '+YIELD',
            'Tensile stress at Yield (Offset 0.2 %)': '+S2',
            'Tensile stress at Maximum Force': '+S1',
            'Maximum Tensile stress': '+S1',
            'Force at Maximum Tensile stress': '+ULT',
            'Maximum Force': '+ULT',
            'Elongation after fracture': '+E',
            'Reduction of area at Area reduction': '+RA'
        }

        data = data.rename(columns=key_map)
        placeholders = set(key_map.values())
        valid_columns = [column for column in data.columns if column in placeholders]
        data = data[valid_columns]
        data = data.to_dict()
        processed_data = dict()

        for key, value in data.items():
            for sub_key, sub_value in value.items():
                    if key in ['+S1', '+S2']:
                        if sub_value < 50000:
                            sub_value = round(sub_value/100) * 100
                        elif sub_value < 100000:
                            sub_value = round(sub_value/500) * 500
                        else:
                            sub_value = round(sub_value/1000) * 1000

                        processed_data[f'{key}{sub_key}+'] = f'{sub_value:,}'
                    elif key in ['+E', '+RA']:
                        sub_value = round(sub_value)

                        processed_data[f'{key}{sub_key}+'] = f'{sub_value:,}'
                    elif key in '+AREA':
                        sub_value = round(sub_value, 3)
                        
                        processed_data[f'{key}{sub_key}+'] = f'{sub_value:,}'
                    else:
                        processed_data[f'{key}{sub_key}+'] = f'{sub_value:,}'
                        
        return processed_data

    def _is_file_loaded(self, data_file, max_attemps = 20):
        attempts = 0

        while attempts < max_attemps:
            try:
                with open(data_file, 'r+'):
                    return True
            except (PermissionError, FileNotFoundError, IOError):
                attempts += 1
                time.sleep(0.5)

        return False

if __name__ == "__main__":  
    logging.basicConfig(level=logging.INFO, format="> %(message)s at %(asctime)s.", datefmt="%H:%M:%S")

    DATA_DIRECTORY = [r"C:\Users\danaz\data", r"C:\Data", r"M:\Data"]
    REPORTS_DIRECTORY = Path.home() / 'Hurst Metallurgical Laboratory'

    FONT = "Bookman Old Style"

    handler = Main()
        
    observer = Observer()
    for directory in DATA_DIRECTORY:
        if os.path.exists(directory):
            observer.schedule(handler, directory)
    observer.start()

    logging.info(f"observation has begun")

    try:
        while observer.is_alive():
            observer.join(1)
    finally:
        observer.stop()
        observer.join()