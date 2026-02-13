import os
import time
import shutil
import logging
import multiprocessing
import subprocess
from concurrent.futures import ProcessPoolExecutor, as_completed
from pdf2docx import Converter
import win32com.client

# ---------- 配置 ----------
SOFFICE_PATH = r"C:\Program Files\LibreOffice\program\soffice.exe"
USE_LIBREOFFICE_FALLBACK = True
LOG_FILE = "pdf_to_docx_merge.log"
# ---------------------------

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[
        logging.FileHandler(LOG_FILE, encoding="utf-8"),
        logging.StreamHandler()
    ]
)


def detect_workers():
    try:
        return max(1, multiprocessing.cpu_count() - 1)
    except Exception:
        return 2


def pdf2docx_convert_worker(args):
    pdf_path, out_folder = args
    base = os.path.splitext(os.path.basename(pdf_path))[0]
    out_path = os.path.join(out_folder, base + ".docx")
    try:
        if os.path.exists(out_path):
            return out_path

        cv = Converter(pdf_path)
        cv.convert(out_path, start=0, end=None)
        cv.close()
        return out_path if os.path.exists(out_path) else None
    except Exception:
        return None


def libreoffice_convert_single(pdf_path, out_folder):
    try:
        os.makedirs(out_folder, exist_ok=True)
        cmd = [
            SOFFICE_PATH,
            "--headless",
            "--convert-to", "docx:MS Word 2007 XML",
            "--outdir", out_folder,
            pdf_path
        ]
        subprocess.run(cmd, capture_output=True, text=True, timeout=180)

        base = os.path.splitext(os.path.basename(pdf_path))[0]
        out_file = os.path.join(out_folder, base + ".docx")
        if os.path.exists(out_file):
            return out_file

        odt_file = os.path.join(out_folder, base + ".odt")
        if os.path.exists(odt_file):
            new_docx = os.path.join(out_folder, base + ".docx")
            shutil.move(odt_file, new_docx)
            return new_docx
        return None
    except Exception:
        return None


def parallel_convert_pdf_folder(input_folder, output_folder, workers=None):
    os.makedirs(output_folder, exist_ok=True)
    pdf_paths = sorted(
        [os.path.join(input_folder, f) for f in os.listdir(input_folder) if f.lower().endswith(".pdf")]
    )
    if not pdf_paths:
        return []

    if workers is None:
        workers = detect_workers()

    succeeded = []

    tasks = [(p, output_folder) for p in pdf_paths]
    with ProcessPoolExecutor(max_workers=workers) as exe:
        futures = [exe.submit(pdf2docx_convert_worker, t) for t in tasks]
        for fut in as_completed(futures):
            result = fut.result()
            if result:
                succeeded.append(result)

    # LibreOffice fallback
    failed = [p for p in pdf_paths if os.path.splitext(os.path.basename(p))[0] + ".docx" not in [os.path.basename(x) for x in succeeded]]
    if USE_LIBREOFFICE_FALLBACK and failed:
        for pdf in failed:
            docx = libreoffice_convert_single(pdf, output_folder)
            if docx:
                succeeded.append(docx)

    return sorted(set(succeeded))


def combine_word_docs_with_images(folder_path, output_path):
    word = win32com.client.Dispatch("Word.Application")
    word.Visible = False

    doc = word.Documents.Add()

    files = sorted(f for f in os.listdir(folder_path) if f.lower().endswith('.docx'))

    if not files:
        logging.error("No .docx files found to merge.")
        return

    for i, filename in enumerate(files):
        file_path = os.path.join(folder_path, filename)
        logging.info(f"Inserting: {file_path}")
        try:
            doc.Application.Selection.InsertFile(file_path)
            if i < len(files) - 1:
                doc.Application.Selection.InsertBreak(7)  # Page break
        except Exception as e:
            logging.error(f"Error inserting {filename}: {e}")

    doc.SaveAs(output_path)
    doc.Close(False)
    word.Quit()
    logging.info(f"✅ Combined document saved as: {output_path}")


def main():
    start = time.time()
    logging.info("==== PDF -> DOCX parallel conversion & merge (Word COM) started ====")

    input_folder = input("请输入包含 PDF 的文件夹路径: ").strip('"').strip()
    if not os.path.isdir(input_folder):
        logging.error("输入的文件夹不存在。")
        return

    out_docx_folder = os.path.join(input_folder, "converted_docx")
    final_output = input("请输入合并后的 Word 文件完整路径 (如 C:\\Users\\User\\Desktop\\merged.docx): ").strip('"').strip()
    if not final_output.lower().endswith(".docx"):
        final_output += ".docx"

    workers = detect_workers()
    succeeded = parallel_convert_pdf_folder(input_folder, out_docx_folder, workers=workers)

    if not succeeded:
        logging.error("没有成功转换的 DOCX，退出。")
        return

    combine_word_docs_with_images(out_docx_folder, final_output)

    elapsed = time.time() - start
    logging.info(f"==== All done. Total elapsed time: {elapsed:.2f} seconds ====")


if __name__ == "__main__":
    main()
