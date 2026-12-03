"""
File & Disk Automation Utilities.
Created for Antigravity Unified Toolkit by Om Patel.
"""

import os
import hashlib
import shutil
import datetime
import pandas as pd


CATEGORIES = {
    'Documents': ['.pdf', '.docx', '.doc', '.txt', '.rtf', '.odt', '.pages'],
    'Spreadsheets': ['.xlsx', '.xls', '.csv', '.tsv', '.ods'],
    'Presentations': ['.pptx', '.ppt', '.key'],
    'Images': ['.jpg', '.jpeg', '.png', '.gif', '.bmp', '.webp', '.svg', '.ico'],
    'Audio': ['.mp3', '.wav', '.aac', '.flac', '.ogg', '.m4a'],
    'Video': ['.mp4', '.mkv', '.avi', '.mov', '.wmv', '.flv'],
    'Archives': ['.zip', '.rar', '.7z', '.tar', '.gz', '.bz2'],
    'Code': ['.py', '.js', '.ts', '.html', '.css', '.json', '.xml', '.c', '.cpp', '.java', '.sql', '.sh'],
    'Executables': ['.exe', '.msi', '.bat', '.cmd', '.ps1'],
    'Fonts': ['.ttf', '.otf', '.woff', '.woff2'],
    'Database': ['.db', '.sqlite', '.mdb', '.accdb'],
    'Torrents': ['.torrent'],
    'Backups': ['.bak', '.backup', '.old']
}


def compute_file_hash(filepath, block_size=65536):
    hasher = hashlib.md5()
    try:
        with open(filepath, 'rb') as f:
            for block in iter(lambda: f.read(block_size), b''):
                hasher.update(block)
        return hasher.hexdigest()
    except Exception:
        return ""


def walk_folder(root_path, extensions=None, max_depth=None, out_dir=None):
    """
    Scans a directory recursively and generates an Excel inventory of all files.
    """
    if not os.path.exists(root_path):
        return {'status': 'Failure', 'message': f"Folder not found: {root_path}"}

    try:
        ext_filter = None
        if extensions:
            ext_filter = [e.lower().strip() if e.startswith('.') else f".{e.lower().strip()}" for e in extensions]

        records = []
        root_depth = root_path.rstrip(os.path.sep).count(os.path.sep)

        for dirpath, _, filenames in os.walk(root_path):
            current_depth = dirpath.rstrip(os.path.sep).count(os.path.sep) - root_depth
            if max_depth is not None and current_depth > max_depth:
                continue

            for fn in filenames:
                ext = os.path.splitext(fn)[1].lower()
                if ext_filter and ext not in ext_filter:
                    continue

                full_path = os.path.join(dirpath, fn)
                try:
                    stat = os.stat(full_path)
                    size_bytes = stat.st_size
                    created = datetime.datetime.fromtimestamp(stat.st_ctime).strftime('%Y-%m-%d %H:%M:%S')
                    modified = datetime.datetime.fromtimestamp(stat.st_mtime).strftime('%Y-%m-%d %H:%M:%S')
                except Exception:
                    size_bytes = 0
                    created = modified = ""

                records.append({
                    'File_Name': fn,
                    'Extension': ext,
                    'Size_KB': round(size_bytes / 1024, 2),
                    'Size_MB': round(size_bytes / (1024 * 1024), 3),
                    'Modified_Time': modified,
                    'Created_Time': created,
                    'Full_Path': full_path,
                    'Folder_Path': dirpath
                })

        df = pd.DataFrame(records)
        dest_dir = out_dir or root_path
        timestamp = datetime.datetime.now().strftime('%d%m%Y_%H%M%S')
        out_excel = os.path.join(dest_dir, f"Folder_Inventory_{timestamp}.xlsx")

        with pd.ExcelWriter(out_excel, engine='openpyxl') as writer:
            df.to_excel(writer, sheet_name='Inventory', index=False)

        return {
            'status': 'Success',
            'message': f"Cataloged {len(records)} files into inventory.",
            'output': out_excel,
            'total_files': len(records)
        }
    except Exception as e:
        return {'status': 'Failure', 'message': f"Error walking directory: {str(e)}"}


def create_folders_bulk(root_path, names_text):
    """
    Creates multiple folders from a list or multi-line text input.
    """
    if not os.path.exists(root_path):
        return {'status': 'Failure', 'message': f"Root folder not found: {root_path}"}

    created = []
    lines = names_text.splitlines() if isinstance(names_text, str) else names_text

    for line in lines:
        folder_name = line.strip()
        if not folder_name:
            continue
        target_path = os.path.join(root_path, folder_name)
        try:
            os.makedirs(target_path, exist_ok=True)
            created.append(target_path)
        except Exception:
            continue

    return {
        'status': 'Success',
        'message': f"Created {len(created)} folder(s) successfully.",
        'folders_created': created
    }


def rename_files_bulk(folder, prefix='', suffix='', find_text='', replace_text='', add_mod_date=False, start_number=0, out_dir=None):
    """
    Renames files in a folder based on rules (prefix, suffix, find/replace, numbering, date).
    """
    if not os.path.exists(folder):
        return {'status': 'Failure', 'message': f"Folder not found: {folder}"}

    try:
        files = [f for f in os.listdir(folder) if os.path.isfile(os.path.join(folder, f))]
        renamed_count = 0
        log = []

        for idx, fn in enumerate(sorted(files)):
            base, ext = os.path.splitext(fn)
            new_base = base

            if find_text:
                new_base = new_base.replace(find_text, replace_text)

            if prefix:
                new_base = f"{prefix}{new_base}"

            if suffix:
                new_base = f"{new_base}{suffix}"

            if start_number > 0:
                new_base = f"{new_base}_{start_number + idx}"

            if add_mod_date:
                full_path = os.path.join(folder, fn)
                mtime = os.path.getmtime(full_path)
                dt_str = datetime.datetime.fromtimestamp(mtime).strftime('%Y%m%d')
                new_base = f"{new_base}_{dt_str}"

            new_fn = f"{new_base}{ext}"
            if new_fn != fn:
                old_p = os.path.join(folder, fn)
                new_p = os.path.join(folder, new_fn)
                os.rename(old_p, new_p)
                renamed_count += 1
                log.append({'Old_Name': fn, 'New_Name': new_fn})

        return {
            'status': 'Success',
            'message': f"Renamed {renamed_count}/{len(files)} files.",
            'renamed_count': renamed_count,
            'details': log
        }
    except Exception as e:
        return {'status': 'Failure', 'message': f"Error renaming files: {str(e)}"}


def auto_sort_files(source_folder, dest_folder=None, categories=None, action='move'):
    """
    Sorts loose files in a folder into categorized subdirectories.
    """
    if not os.path.exists(source_folder):
        return {'status': 'Failure', 'message': f"Source folder not found: {source_folder}"}

    try:
        target_base = dest_folder or source_folder
        active_cats = categories or CATEGORIES

        ext_to_cat = {}
        for cat, exts in active_cats.items():
            for e in exts:
                ext_to_cat[e.lower()] = cat

        files = [f for f in os.listdir(source_folder) if os.path.isfile(os.path.join(source_folder, f))]
        sorted_counts = {}

        for fn in files:
            ext = os.path.splitext(fn)[1].lower()
            cat = ext_to_cat.get(ext, 'Others')
            cat_dir = os.path.join(target_base, cat)
            os.makedirs(cat_dir, exist_ok=True)

            src_p = os.path.join(source_folder, fn)
            dst_p = os.path.join(cat_dir, fn)

            if action == 'move':
                shutil.move(src_p, dst_p)
            else:
                shutil.copy2(src_p, dst_p)

            sorted_counts[cat] = sorted_counts.get(cat, 0) + 1

        return {
            'status': 'Success',
            'message': f"Organized {len(files)} files into {len(sorted_counts)} category folders.",
            'breakdown': sorted_counts
        }
    except Exception as e:
        return {'status': 'Failure', 'message': f"Error auto-sorting files: {str(e)}"}


def find_duplicates(root_folder, out_dir=None):
    """
    Finds exact binary duplicate files in a folder tree using MD5 hashing.
    Generates an Excel duplicate report.
    """
    if not os.path.exists(root_folder):
        return {'status': 'Failure', 'message': f"Folder not found: {root_folder}"}

    try:
        hash_map = {}
        for dirpath, _, filenames in os.walk(root_folder):
            for fn in filenames:
                fp = os.path.join(dirpath, fn)
                try:
                    h = compute_file_hash(fp)
                    if h:
                        size = os.path.getsize(fp)
                        hash_map.setdefault(h, []).append((fp, fn, size))
                except Exception:
                    continue

        dup_rows = []
        dup_group = 1
        total_wasted_bytes = 0

        for h, file_list in hash_map.items():
            if len(file_list) > 1:
                size = file_list[0][2]
                total_wasted_bytes += size * (len(file_list) - 1)
                for fp, fn, sz in file_list:
                    dup_rows.append({
                        'Duplicate_Group': f"Group_{dup_group}",
                        'File_Name': fn,
                        'File_Path': fp,
                        'Size_KB': round(sz / 1024, 2),
                        'MD5_Hash': h
                    })
                dup_group += 1

        df = pd.DataFrame(dup_rows)
        dest_dir = out_dir or root_folder
        timestamp = datetime.datetime.now().strftime('%d%m%Y_%H%M%S')
        out_excel = os.path.join(dest_dir, f"Duplicate_Files_Report_{timestamp}.xlsx")

        with pd.ExcelWriter(out_excel, engine='openpyxl') as writer:
            df.to_excel(writer, sheet_name='Duplicates', index=False)

        return {
            'status': 'Success',
            'message': f"Found {len(dup_rows)} duplicate files across {dup_group - 1} groups ({round(total_wasted_bytes / (1024*1024), 2)} MB wasted space).",
            'output': out_excel,
            'duplicate_groups': dup_group - 1,
            'total_duplicates': len(dup_rows),
            'wasted_mb': round(total_wasted_bytes / (1024 * 1024), 2)
        }
    except Exception as e:
        return {'status': 'Failure', 'message': f"Error finding duplicates: {str(e)}"}
