import time
import shutil
import ctypes
import logging
import tempfile
import pythoncom
import pandas as pd
import win32com.client as win32
from pathlib import Path
from docx import Document
from docx.shared import Pt
from watchdog.observers import Observer
from watchdog.events import FileSystemEventHandler

DATA_DIRECTORY = [r"M:\Data"]
REPORTS_DIRECTORY = Path.home() / "Hurst Metallurgical Laboratory"
FONT = "Bookman Old Style"

def _pipe(path):
    is_file = path.is_file()
    is_csv = path.suffix == '.csv'
    is_primary = '_2' not in path.stem

    if is_file and is_csv and is_primary and _is_file_loaded(path):
        _reporting(path.stem, _processing(pd.read_csv(path, skiprows=[0,2], index_col=0)))

def _reporting(name, processed_data):
    if '_1' in name:
        name = f'{name.split("_1")[0]}.docx'
    else:
        name = f'{name}.docx'

    try:
        report = None
        report_path = None
        word_doc = None
        copy_path = Path(tempfile.gettempdir()) / name

        for index in Path(REPORTS_DIRECTORY).rglob('*.docx'):
            if name == index.name:
                report_path = index.resolve()
                try:
                    report = Document(report_path)
                except PermissionError:
                    shutil.copy2(report_path, copy_path)
                    report = Document(copy_path)
                    word = win32.GetActiveObject("Word.Application")
                    word_doc = next(d for d in word.Documents if d.Name == name)

        if report is None:
            ctypes.windll.user32.MessageBoxW(0, f"file by the name of {name} was not found.", "Report Automator", 0x10)
            return 
        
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

        if word_doc:
            report.save(copy_path)
            word_doc.Content.Delete()
            word_doc.Content.InsertFile(str(copy_path))
            word_doc.Save()
            copy_path.unlink(missing_ok=True)
        else:
            report.save(report_path)

        logging.info(f'saved the data to {report_path}.')

    except Exception as error:
        ctypes.windll.user32.MessageBoxW(0, str(error), "Report Automator", 0x10)

def _processing(data):    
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
                elif key == '+AREA':
                    processed_data[f'{key}{sub_key}+'] = f'{sub_value:,.3f}'
                else:
                    processed_data[f'{key}{sub_key}+'] = f'{sub_value:,}'
    
    return processed_data

def _is_file_loaded(data_file, max_attempts = 20):
    attempts = 0

    while attempts < max_attempts:
        try:
            with open(data_file, 'r+'):
                return True
            
        except (PermissionError, FileNotFoundError, IOError):
            attempts += 1
            time.sleep(0.5)

    return False


class Event(FileSystemEventHandler):
    def on_created(self, event): 
        pythoncom.CoInitialize()
        try:
            _pipe(Path(event.src_path))
        except Exception:
            logging.exception(f"failed on {event.src_path}")
        finally:
            pythoncom.CoUninitialize()


def _create_observer(handler, directories, watched):
    obs = Observer()
    obs.start()
    watched.clear()
    for directory in directories:
        try:
            if Path(directory).is_dir():
                watched[directory] = obs.schedule(handler, directory)
                logging.info(f"watching {directory}")
        except OSError:
            logging.warning(f"could not access {directory}, will retry")
            
    return obs


if __name__ == "__main__":
    logging.basicConfig(
        level=logging.INFO,
        format="> %(message)s at %(asctime)s.",
        datefmt="%H:%M:%S",
    )

    handler = Event()
    watched = {}
    observer = _create_observer(handler, DATA_DIRECTORY, watched)
    logging.info("observation has begun")

    try:
        while True:
            observer.join(5)
            
            if not observer.is_alive():
                logging.warning("observer stopped; restarting...")
                try:
                    observer.stop()
                    observer.join(timeout=2)
                except Exception:
                    pass
                observer = _create_observer(handler, DATA_DIRECTORY, watched)
                continue

            for directory in DATA_DIRECTORY:
                try:
                    is_available = Path(directory).is_dir()
                except OSError:
                    is_available = False

                if not is_available and directory in watched:
                    logging.warning(f"lost access to {directory}; resetting watch")
                    try:
                        observer.unschedule(watched.pop(directory))
                    except Exception:
                        watched.pop(directory, None)

                    try:
                        observer.stop()
                        observer.join(timeout=2)
                    except Exception:
                        pass
                    observer = _create_observer(handler, DATA_DIRECTORY, watched)
                    break

                if is_available and directory not in watched:
                    try:
                        watched[directory] = observer.schedule(handler, directory)
                        logging.info(f"watching {directory}")
                    except OSError:
                        logging.warning(f"could not watch {directory}, will retry")
    finally:
        try:
            observer.stop()
            observer.join(timeout=5)
        except Exception:
            pass