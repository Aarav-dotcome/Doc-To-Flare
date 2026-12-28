#!/usr/bin/env python3
"""
Folder Watcher for Doc to Flare Converter
Monitors the uploads folder next to this script for new files
Automatically converts them to .htm
Saves to the outputs folder next to this script
"""

import os
import sys
import threading
import time
from pathlib import Path
from datetime import datetime
import subprocess
from watchdog.observers import Observer
from watchdog.events import FileSystemEventHandler

# Force UTF-8 output so emoji in print() don't crash on Windows (cp1252).
try:
    sys.stdout.reconfigure(encoding="utf-8")
    sys.stderr.reconfigure(encoding="utf-8")
except (AttributeError, ValueError):
    pass

class DocConversionHandler(FileSystemEventHandler):
    """Handle file creation events in the uploads folder."""
    
    def __init__(self, uploads_dir, outputs_dir, logs_dir):
        self.uploads_dir = Path(uploads_dir)
        self.outputs_dir = Path(outputs_dir)
        self.logs_dir = Path(logs_dir)
        self.lock = threading.Lock()  # One conversion at a time
        self.converted = {}  # File -> its size and time when it was converted
    
    def on_created(self, event):
        """Called when a file is created."""
        if not event.is_directory:
            self.handle_file(Path(event.src_path))
    
    def on_moved(self, event):
        """Called when a file is renamed or moved inside the folder. Many browsers
        download under a temporary name and rename the file when it is complete."""
        if not event.is_directory:
            self.handle_file(Path(event.dest_path))
    
    def on_modified(self, event):
        """Called when a file changes, such as when a newer version is copied
        over a file that has the same name."""
        if not event.is_directory:
            self.handle_file(Path(event.src_path))
    
    def convert_waiting_files(self):
        """Convert files that were added while the watcher was not running.
        A file is skipped when its topic is already newer than the file."""
        for file_path in sorted(self.uploads_dir.iterdir()):
            topic = self.outputs_dir / (file_path.stem + '.htm')
            if not file_path.is_file():
                continue
            if topic.exists() and topic.stat().st_mtime >= file_path.stat().st_mtime:
                # Remember it, so a newer version is recognized as one
                self.converted.setdefault(file_path.name, self._file_version(file_path))
                continue
            if topic.exists():
                self.converted[file_path.name] = None  # An older version was converted before
            self.handle_file(file_path)
    
    def handle_file(self, file_path):
        """Convert a file if it is a supported type and is not converted yet."""
        # Skip temporary files
        if file_path.name.startswith('~') or file_path.name.startswith('.'):
            return
        
        # Check if it's a supported file type
        ext = file_path.suffix.lower()
        if ext not in ['.pdf', '.docx', '.doc']:
            return
        
        # Nothing to do when this version is already converted
        if self.converted.get(file_path.name) == self._file_version(file_path):
            return
        
        # Wait a moment for file to finish writing
        time.sleep(0.5)
        
        # Check if file is still being written
        if not self._is_file_ready(file_path):
            return
        
        # Skip if this version of the file is already converted
        with self.lock:
            version = self._file_version(file_path)
            if version is None or self.converted.get(file_path.name) == version:
                return
            if file_path.name in self.converted:
                timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                message = f"🔄 [{timestamp}] New version detected: {file_path.name}"
                print(message)
                self._write_log(message)
            self.converted[file_path.name] = version
            self.convert_file(file_path)
    
    def _file_version(self, file_path):
        """The size and time of a file, or None if it no longer exists."""
        try:
            stat = file_path.stat()
            return stat.st_size, stat.st_mtime
        except OSError:
            return None
    
    def _is_file_ready(self, file_path, check_count=5):
        """Check if file is ready (finished writing)."""
        try:
            for _ in range(check_count):
                size_before = file_path.stat().st_size
                time.sleep(0.2)
                size_after = file_path.stat().st_size
                if size_before == size_after:
                    return True
            return True
        except:
            return False
    
    def convert_file(self, file_path):
        """Convert a single file."""
        timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        log_entry = f"\n{'='*70}\n[{timestamp}] Processing: {file_path.name}\n"
        
        try:
            # Generate output filename
            output_filename = file_path.stem + '.htm'
            output_path = self.outputs_dir / output_filename
            
            log_entry += f"📤 Input: {file_path}\n"
            log_entry += f"📥 Output: {output_path}\n"
            
            # Run the converter
            cmd = [
                sys.executable,
                str(Path(__file__).parent / 'convert_doc.py'),
                str(file_path),
                str(output_path)
            ]
            
            # text=True + encoding="utf-8" so the child's UTF-8 output (incl. emoji)
            # decodes correctly. errors="replace" keeps a stray byte from crashing
            # the reader thread. Without this, stdout comes back as None.
            result = subprocess.run(
                cmd,
                capture_output=True,
                text=True,
                encoding="utf-8",
                errors="replace",
                timeout=300
            )
            
            if result.returncode == 0:
                log_entry += f"✅ SUCCESS\n"
                log_entry += f"📄 Output: {output_path.name}\n"
                try:
                    log_entry += f"💾 Size: {output_path.stat().st_size} bytes\n"
                except OSError:
                    log_entry += f"💾 Size: (output file not found)\n"
                print(f"✅ [{timestamp}] Converted: {file_path.name} → {output_filename}")
            else:
                log_entry += f"❌ FAILED\n"
                error = (result.stderr or '').strip() or (result.stdout or '').strip() or 'No details were given.'
                log_entry += f"Error: {error}\n"
                print(f"❌ [{timestamp}] Failed: {file_path.name}")
                print(f"   {error}")
            
            # Guard against None stdout (e.g. if the reader stream was empty/dropped).
            log_entry += result.stdout or ""
        
        except subprocess.TimeoutExpired:
            log_entry += f"❌ TIMEOUT - File took too long to process\n"
            print(f"❌ [{timestamp}] Timeout: {file_path.name}")
        
        except Exception as e:
            log_entry += f"❌ ERROR: {str(e)}\n"
            print(f"❌ [{timestamp}] Error: {str(e)}")
        
        finally:
            # Write to log file
            self._write_log(log_entry)
    
    def _write_log(self, message):
        """Write message to log file."""
        try:
            log_file = self.logs_dir / 'conversion.log'
            with open(log_file, 'a', encoding='utf-8') as f:
                f.write(message)
                f.write('\n')
        except Exception as e:
            print(f"⚠️  Could not write to log: {e}")

def main():
    """Start the folder watcher."""
    
    # Define paths
    base_dir = Path(__file__).parent
    uploads_dir = base_dir / 'uploads'
    outputs_dir = base_dir / 'outputs'
    logs_dir = base_dir / 'logs'
    
    # Check if directories exist
    if not uploads_dir.exists():
        print(f"❌ Error: {uploads_dir} does not exist!")
        sys.exit(1)
    
    if not outputs_dir.exists():
        print(f"❌ Error: {outputs_dir} does not exist!")
        sys.exit(1)
    
    if not logs_dir.exists():
        logs_dir.mkdir(parents=True, exist_ok=True)
    
    # Check if convert_doc.py exists
    converter_script = base_dir / 'convert_doc.py'
    if not converter_script.exists():
        print(f"❌ Error: convert_doc.py not found in {base_dir}")
        sys.exit(1)
    
    print("\n" + "="*70)
    print("🚀 Doc to Flare - Folder Watcher")
    print("="*70)
    print(f"\n📁 Watching folder: {uploads_dir}")
    print(f"📥 Output folder: {outputs_dir}")
    print(f"📋 Logs folder: {logs_dir}")
    print(f"\n⏳ Waiting for files... (Press Ctrl+C to stop)\n")
    print("="*70 + "\n")
    
    # Create event handler and observer
    event_handler = DocConversionHandler(uploads_dir, outputs_dir, logs_dir)
    observer = Observer()
    observer.schedule(event_handler, str(uploads_dir), recursive=False)
    
    try:
        observer.start()
        event_handler.convert_waiting_files()
        
        # Keep the script running
        while True:
            time.sleep(1)
    
    except KeyboardInterrupt:
        print("\n\n⏹️  Stopping folder watcher...")
        observer.stop()
        print("✅ Watcher stopped.\n")
    
    except Exception as e:
        print(f"\n❌ Error: {e}\n")
        observer.stop()
        sys.exit(1)
    
    observer.join()

if __name__ == '__main__':
    main()
