"""
Clipboard AI Background Remover
-------------------------------
แอปสแกน Clipboard: เมื่อผู้ใช้ Copy รูปภาพ โปรแกรมจะใช้ AI (rembg / U²-Net / IS-Net)
ตรวจจับ "วัตถุหลักของภาพ" แล้วตัดพื้นหลังออกให้โปร่งใส จากนั้นเขียนรูปกลับเข้า Clipboard
พร้อมให้กด Ctrl + V ใน PowerPoint / Word / Canva

ติดตั้ง (GPU NVIDIA - CUDA):
    pip uninstall -y onnxruntime
    pip install pillow pywin32 "rembg[gpu]"
    (ต้องมี NVIDIA driver + CUDA + cuDNN ที่ตรงกับเวอร์ชัน onnxruntime-gpu)
ติดตั้ง (GPU ทุกยี่ห้อบน Windows - DirectML):
    pip uninstall -y onnxruntime onnxruntime-gpu
    pip install pillow pywin32 rembg onnxruntime-directml pooch pymatting scikit-image scipy jsonschema opencv-python-headless
ติดตั้ง (CPU อย่างเดียว):
    pip install pillow pywin32 "rembg[cpu]"
รันโปรแกรม: python clipboard_bg_remover_ai.py

หมายเหตุ: ครั้งแรกที่ใช้แต่ละโมเดล rembg จะดาวน์โหลดไฟล์โมเดล (~40-170 MB) อัตโนมัติ
          ต้องต่ออินเทอร์เน็ตแค่ครั้งแรก หลังจากนั้นใช้งานออฟไลน์ได้
"""

import io
import queue
import struct
import threading
import time
import ctypes
import tkinter as tk
from tkinter import ttk
from datetime import datetime

from PIL import Image, ImageChops, ImageGrab
import win32clipboard  # จาก pywin32

# =============================================================================
# ส่วนที่ 1/3: การตั้งค่าและ AI ENGINE (ประมวลผลภาพ)
# -----------------------------------------------------------------------------
# หน้าที่ของส่วนนี้คือ "สมอง" ของโปรแกรม:
#   - เก็บค่าตั้งต้นและรายชื่อโมเดล AI ให้เลือกใช้ (MODES)
#   - เลือก hardware ที่เร็วที่สุดที่มี (GPU CUDA/DirectML หรือ CPU) พร้อม fallback
#     อัตโนมัติถ้า provider ตัวแรกใช้ไม่ได้
#   - โหลดโมเดล AI มา cache ไว้ (กันโหลดซ้ำ ทำให้ใช้ครั้งต่อไปเร็วขึ้น)
#   - ฟังก์ชันหลัก remove_background_ai(): ย่อรูปใหญ่ -> ส่งเข้า AI ตัดพื้นหลัง
#     -> ขยายกลับขนาดเดิม -> เช็คว่า AI เจอวัตถุจริงไหมก่อนคืนผลลัพธ์
#   - remove_white_background(): โหมดสำรองแบบไม่ใช้ AI (ตัดเฉพาะพิกเซลสีขาว)
# =============================================================================

# ---------------------------- ค่าตั้งต้น ----------------------------
POLL_INTERVAL_MS = 300     # ความถี่ในการตรวจ Clipboard (มิลลิวินาที)
WHITE_THRESHOLD = 235      # ใช้เฉพาะโหมด "ขาวเท่านั้น"
MAX_SIDE = 2048            # ย่อรูปที่ใหญ่เกินนี้ก่อนประมวลผล (กันช้า/กินแรม) 0 = ไม่ย่อ

# โหมดการตัดพื้นหลัง: ชื่อที่แสดง -> ชื่อโมเดลของ rembg (None = ใช้โหมดขาวเท่านั้น)
MODES = {
    "AI ทั่วไป (แนะนำ)":        "isnet-general-use",
    "AI เร็ว/เบา":              "u2netp",
    "AI คน/ภาพถ่ายบุคคล":       "u2net_human_seg",
    "AI คุณภาพสูง (ช้ากว่า)":    "birefnet-general-lite",
    "ขาวเท่านั้น (ไม่ใช้ AI)":   None,
}


# ------------------------- ส่วนประมวลผลรูปภาพ -------------------------
_sessions = {}  # แคชโมเดลที่โหลดแล้ว จะได้ไม่ต้องโหลดซ้ำ
_session_lock = threading.Lock()


_load_notes = {}  # ข้อความแจ้งผลการลองแต่ละ provider ของแต่ละโมเดล


def pick_providers():
    """รายการตัวรัน ONNX ที่ใช้ได้ เรียงจากเร็วไปช้า: CUDA -> DirectML -> CPU"""
    import onnxruntime as ort
    available = ort.get_available_providers()
    order = ["CUDAExecutionProvider", "DmlExecutionProvider", "CPUExecutionProvider"]
    return [p for p in order if p in available] or ["CPUExecutionProvider"]


def get_session(model_name: str):
    with _session_lock:  # กันโหลดโมเดลซ้อนกันหลาย thread
        if model_name in _sessions:
            return _sessions[model_name]
        from rembg import new_session  # import ตอนใช้งาน เพื่อให้หน้าต่างเปิดเร็ว

        notes = []
        last_err = None
        for prov in pick_providers():
            try:
                _sessions[model_name] = new_session(model_name, providers=[prov])
                _load_notes[model_name] = notes
                return _sessions[model_name]
            except BaseException as e:  # CUDA พัง (เช่น arch mismatch) -> ลองตัวถัดไป
                last_err = e
                short = str(e).replace("\n", " ")[:120]
                notes.append(f"{prov} ใช้ไม่ได้ ({type(e).__name__}: {short}...) ลองตัวถัดไป")
        _load_notes[model_name] = notes
        raise last_err


def active_provider(model_name: str) -> str:
    """คืนชื่อ provider ที่โมเดลใช้งานจริง (ตัวแรกในรายการ)"""
    try:
        return _sessions[model_name].inner_session.get_providers()[0]
    except Exception:
        return "?"


def remove_background_ai(img: Image.Image, model_name: str, alpha_matting: bool):
    """ใช้ AI หาวัตถุหลักแล้วตัดพื้นหลังออก คืนค่า (รูป RGBA, มีส่วนที่ถูกตัดหรือไม่)"""
    from rembg import remove

    img = img.convert("RGBA")
    orig_size = img.size

    # ย่อรูปที่ใหญ่มากก่อนส่งให้ AI
    work = img
    if MAX_SIDE and max(img.size) > MAX_SIDE:
        scale = MAX_SIDE / max(img.size)
        work = img.resize((int(img.width * scale), int(img.height * scale)), Image.LANCZOS)

    session = get_session(model_name)
    out = remove(
        work,
        session=session,
        alpha_matting=alpha_matting,                 # ทำขอบนุ่ม เหมาะกับผม/ขนสัตว์
        alpha_matting_foreground_threshold=240,
        alpha_matting_background_threshold=10,
        alpha_matting_erode_size=10,
    ).convert("RGBA")

    # ขยายกลับเป็นขนาดเดิม
    if out.size != orig_size:
        out = out.resize(orig_size, Image.LANCZOS)

    alpha = out.getchannel("A")
    lo, hi = alpha.getextrema()
    if hi == 0:        # AI ไม่เจอวัตถุเลย (ทุกพิกเซลโปร่งใส) -> ไม่แตะรูปต้นฉบับ
        return img, False
    if lo == 255:      # ไม่มีส่วนไหนถูกตัดออก
        return img, False
    return out, True


def remove_white_background(img: Image.Image, threshold: int = WHITE_THRESHOLD):
    """โหมดเดิม: เปลี่ยนพิกเซลสีขาวเป็นโปร่งใส"""
    img = img.convert("RGBA")
    r, g, b, a = img.split()
    lut = [255 if v > threshold else 0 for v in range(256)]
    r_mask, g_mask, b_mask = r.point(lut), g.point(lut), b.point(lut)
    white_mask = ImageChops.darker(ImageChops.darker(r_mask, g_mask), b_mask)
    if white_mask.getbbox() is None:
        return img, False
    new_alpha = ImageChops.multiply(a, ImageChops.invert(white_mask))
    img.putalpha(new_alpha)
    return img, True


# =============================================================================
# ส่วนที่ 2/3: การจัดการ CLIPBOARD ของ WINDOWS
# -----------------------------------------------------------------------------
# หน้าที่ของส่วนนี้คือเชื่อมโปรแกรมเข้ากับ Clipboard ของ Windows โดยตรง:
#   - clipboard_sequence(): เช็คเลขลำดับ Clipboard ของ Windows (เปลี่ยนทุกครั้งที่
#     มีการ Copy ใหม่) ใช้แทนการอ่านข้อมูลรูปทุกรอบเพื่อความเร็ว
#   - grab_image_from_clipboard(): ดึงรูปออกจาก Clipboard สองทาง (ลอง PIL ก่อน
#     แล้ว fallback ไปอ่านฟอร์แมต PNG ดิบถ้าจำเป็น เช่น Copy จากเบราว์เซอร์)
#   - build_dibv5(): แพ็คข้อมูลภาพเป็นฟอร์แมต DIBV5 ของ Windows (bitmap ที่
#     รองรับ Alpha/โปร่งใส) ด้วยการ pack header + พิกเซลแบบ binary
#   - set_clipboard_image(): เขียนรูปที่ตัดพื้นหลังแล้วกลับเข้า Clipboard พร้อม
#     กัน 2 ฟอร์แมต (PNG + DIBV5) ให้ paste เข้า Word/PowerPoint/Canva ได้ครบ
# =============================================================================

def clipboard_sequence() -> int:
    """เลขลำดับ Clipboard ของ Windows จะเปลี่ยนทุกครั้งที่มีการ Copy ใหม่"""
    return ctypes.windll.user32.GetClipboardSequenceNumber()


def grab_image_from_clipboard():
    """อ่านรูปจาก Clipboard: ลอง ImageGrab ก่อน ถ้าไม่ได้ลองอ่านฟอร์แมต PNG ตรง ๆ (เช่น Copy จากเบราว์เซอร์)"""
    try:
        data = ImageGrab.grabclipboard()
        if isinstance(data, Image.Image):
            return data
    except Exception:
        pass
    try:
        png_fmt = win32clipboard.RegisterClipboardFormat("PNG")
        win32clipboard.OpenClipboard()
        try:
            if win32clipboard.IsClipboardFormatAvailable(png_fmt):
                raw = win32clipboard.GetClipboardData(png_fmt)
                return Image.open(io.BytesIO(raw)).convert("RGBA")
        finally:
            win32clipboard.CloseClipboard()
    except Exception:
        pass
    return None


def build_dibv5(img: Image.Image) -> bytes:
    """สร้างข้อมูล CF_DIBV5 (BGRA, มี Alpha)"""
    w, h = img.size
    pixels = img.transpose(Image.FLIP_TOP_BOTTOM).tobytes("raw", "BGRA")
    header = struct.pack(
        "<IiiHHIIiiII" "IIII" "I" "36s" "III" "I" "III",
        124, w, h, 1, 32, 3, len(pixels), 0, 0, 0, 0,
        0x00FF0000, 0x0000FF00, 0x000000FF, 0xFF000000,
        0x73524742,
        b"\x00" * 36,
        0, 0, 0,
        4,
        0, 0, 0,
    )
    return header + pixels


def set_clipboard_image(img: Image.Image) -> None:
    """เขียนรูปโปร่งใสกลับ Clipboard ทั้งฟอร์แมต PNG และ DIBV5"""
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    png_bytes = buf.getvalue()
    dib_bytes = build_dibv5(img)
    png_fmt = win32clipboard.RegisterClipboardFormat("PNG")

    for _ in range(10):
        try:
            win32clipboard.OpenClipboard()
            break
        except Exception:
            time.sleep(0.05)
    else:
        raise RuntimeError("เปิด Clipboard ไม่ได้")

    try:
        win32clipboard.EmptyClipboard()
        win32clipboard.SetClipboardData(png_fmt, png_bytes)
        win32clipboard.SetClipboardData(win32clipboard.CF_DIBV5, dib_bytes)
    finally:
        win32clipboard.CloseClipboard()


# =============================================================================
# ส่วนที่ 3/3: GUI และ MAIN LOOP (การทำงานร่วมกันทั้งระบบ)
# -----------------------------------------------------------------------------
# หน้าที่ของส่วนนี้คือหน้าจอผู้ใช้ และตัวประสานงานทุกส่วนเข้าด้วยกัน:
#   - สร้าง UI: สถานะ, dropdown เลือกโหมด AI, checkbox alpha matting, ปุ่ม
#     เปิด/ปิดสแกน, กล่อง log
#   - ใช้ queue.Queue() เป็นตัวกลางส่งผลลัพธ์จาก background thread (รัน AI
#     หนักๆ) กลับมายัง main thread (จัดการ GUI/Clipboard) กันหน้าต่างค้าง
#   - poll(): ลูปหลักทำงานทุก POLL_INTERVAL_MS เช็ค Clipboard เปลี่ยนไหม ถ้า
#     เปลี่ยนและเป็นรูป -> ส่งไปประมวลผล (แยก thread ถ้าเป็นโหมด AI)
#   - drain_results()/finish(): รับผลจาก queue มาอัปเดต UI/log แล้วเขียนรูป
#     ใหม่กลับ Clipboard พร้อมอัปเดตตัวนับจำนวนรูปที่ประมวลผลแล้ว
#
#   ภาพรวมการไหลของข้อมูล:
#   Copy รูป -> (3) ตรวจพบการเปลี่ยนแปลง -> (2) ดึงรูปออกมา
#            -> (1) AI ตัดพื้นหลัง -> (2) เขียนกลับ Clipboard
#            -> (3) อัปเดต UI ให้ผู้ใช้เห็นว่าพร้อม Paste แล้ว
# =============================================================================

class App:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.scanning = True
        self.busy = False                 # กำลังให้ AI ประมวลผลรูปอยู่หรือไม่
        self.loading = False              # กำลังโหลดโมเดลอยู่หรือไม่ (ไม่บล็อกการสแกน)
        self.processed = 0
        self.last_seq = clipboard_sequence()
        self.results = queue.Queue()      # ผลลัพธ์จาก thread ประมวลผล -> thread หลัก

        root.title("Clipboard AI Background Remover")
        root.geometry("480x470")
        root.resizable(False, False)
        root.attributes("-topmost", True)
        root.protocol("WM_DELETE_WINDOW", self.exit_app)

        self.status_var = tk.StringVar()
        self.status_label = tk.Label(root, textvariable=self.status_var,
                                     font=("Segoe UI", 16, "bold"), pady=10)
        self.status_label.pack(fill="x")

        self.count_var = tk.StringVar(value="รูปที่ลบพื้นหลังแล้ว: 0")
        tk.Label(root, textvariable=self.count_var, font=("Segoe UI", 10)).pack()

        tk.Label(root, text="วิธีใช้: เปิดสแกน -> Copy รูป -> รอสักครู่ -> Paste (Ctrl+V)",
                 font=("Segoe UI", 9), fg="#555").pack(pady=(4, 6))
        tk.Label(root, text="Ai คุณภาพสูง gpu ควรมี VRAM 4GB ขึ้นไป (U²-Net / IS-Net) ถ้าไม่พอให้ใช้โหมดขาวเท่านั้น",
                 font=("Segoe UI", 9), fg="#555").pack(pady=(4, 6))

        # --- ตัวเลือกโหมด ---
        opt = tk.Frame(root)
        opt.pack(pady=4, fill="x", padx=12)
        tk.Label(opt, text="โหมด:", font=("Segoe UI", 9, "bold")).grid(row=0, column=0, sticky="w")
        self.mode_var = tk.StringVar(value=list(MODES)[0])
        self.mode_box = ttk.Combobox(opt, textvariable=self.mode_var, values=list(MODES),
                                     state="readonly", width=32)
        self.mode_box.grid(row=0, column=1, padx=8)
        self.mode_box.bind("<<ComboboxSelected>>", self.on_mode_change)

        self.matting_var = tk.BooleanVar(value=False)
        tk.Checkbutton(opt, text="ขอบนุ่ม (Alpha Matting – เหมาะกับผม/ขนสัตว์ แต่ช้ากว่า)",
                       variable=self.matting_var, font=("Segoe UI", 9)
                       ).grid(row=1, column=0, columnspan=2, sticky="w", pady=(4, 0))

        # --- ปุ่มควบคุม ---
        btn_frame = tk.Frame(root)
        btn_frame.pack(pady=8)
        self.toggle_btn = tk.Button(btn_frame, width=18, height=2,
                                    font=("Segoe UI", 10, "bold"),
                                    command=self.toggle_scanning)
        self.toggle_btn.grid(row=0, column=0, padx=8)
        tk.Button(btn_frame, text="ปิดโปรแกรม", width=18, height=2,
                  font=("Segoe UI", 10, "bold"), bg="#e74c3c", fg="white",
                  command=self.exit_app).grid(row=0, column=1, padx=8)

        tk.Label(root, text="บันทึกการทำงาน", font=("Segoe UI", 9, "bold")).pack(anchor="w", padx=12, pady=(6, 0))
        self.log = tk.Text(root, height=8, state="disabled", font=("Consolas", 9))
        self.log.pack(fill="both", expand=True, padx=12, pady=(2, 12))

        self.refresh_status()
        self.write_log("เริ่มทำงาน กำลังสแกน Clipboard...")
        self.preload_model()
        self.poll()

    # ---------- ส่วนช่วย ----------
    def current_model(self):
        return MODES[self.mode_var.get()]

    def refresh_status(self):
        if not self.scanning:
            self.status_var.set("■ หยุดทำงาน")
            self.status_label.config(fg="#c0392b")
            self.toggle_btn.config(text="เปิดการสแกน", bg="#27ae60", fg="white")
            return
        self.toggle_btn.config(text="หยุดชั่วคราว", bg="#f39c12", fg="white")
        if self.loading and not self.busy:
            self.status_var.set("● สแกนอยู่ (กำลังโหลดโมเดล...)")
            self.status_label.config(fg="#1e8e3e")
        elif self.busy:
            self.status_var.set("⏳ AI กำลังตัดพื้นหลัง...")
            self.status_label.config(fg="#d68910")
        else:
            self.status_var.set("● กำลังสแกน...")
            self.status_label.config(fg="#1e8e3e")

    def write_log(self, msg: str):
        self.log.config(state="normal")
        self.log.insert("end", f"[{datetime.now():%H:%M:%S}] {msg}\n")
        self.log.see("end")
        self.log.config(state="disabled")

    def preload_model(self):
        """โหลดโมเดลล่วงหน้าใน thread แยก เพื่อให้ Copy ครั้งแรกไม่ต้องรอนาน"""
        model = self.current_model()
        if model is None:
            return
        self.loading = True
        self.refresh_status()
        self.write_log(f"กำลังโหลดโมเดล {model} (ครั้งแรกอาจต้องดาวน์โหลด)...")

        def work():
            try:
                get_session(model)
                for note in _load_notes.get(model, []):
                    self.results.put(("note", note))
                self.results.put(("loaded", f"{model} [{active_provider(model)}]"))
            except BaseException as e:  # รวม SystemExit ที่ rembg อาจโยนเมื่อไม่มี onnxruntime
                self.results.put(("load_error", f"โหลดโมเดลไม่สำเร็จ: {type(e).__name__}: {e}"))

        threading.Thread(target=work, daemon=True).start()

    def on_mode_change(self, _event=None):
        self.write_log(f"เปลี่ยนโหมดเป็น: {self.mode_var.get()}")
        if not self.loading:
            self.preload_model()

    # ---------- ปุ่มต่าง ๆ ----------
    def toggle_scanning(self):
        self.scanning = not self.scanning
        if self.scanning:
            self.last_seq = clipboard_sequence()
            self.write_log("เปิดการสแกน")
        else:
            self.write_log("หยุดการสแกนชั่วคราว")
        self.refresh_status()

    def exit_app(self):
        self.root.destroy()

    # ---------- ลูปหลัก ----------
    def poll(self):
        self.drain_results()
        if self.scanning and not self.busy:
            try:
                self.check_clipboard()
            except Exception as e:
                self.write_log(f"ผิดพลาด: {e}")
        self.root.after(POLL_INTERVAL_MS, self.poll)

    def check_clipboard(self):
        seq = clipboard_sequence()
        if seq == self.last_seq:
            return
        self.last_seq = seq

        data = grab_image_from_clipboard()
        if data is None:
            self.write_log("Clipboard เปลี่ยน แต่ไม่ใช่รูปภาพ ข้ามไป")
            return

        model = self.current_model()
        matting = self.matting_var.get()
        self.write_log(f"พบรูปภาพ {data.width}x{data.height} กำลังประมวลผล...")

        if model is None:
            # โหมดขาวเท่านั้น เร็วมาก ทำใน thread หลักได้เลย
            result, changed = remove_white_background(data)
            self.finish(result, changed)
            return

        self.busy = True
        self.refresh_status()

        def work():
            try:
                result, changed = remove_background_ai(data, model, matting)
                self.results.put(("done", result, changed))
            except BaseException as e:
                self.results.put(("error", f"AI ผิดพลาด: {type(e).__name__}: {e}"))

        threading.Thread(target=work, daemon=True).start()

    def drain_results(self):
        """รับผลจาก thread ประมวลผล แล้วเขียนกลับ Clipboard ใน thread หลัก"""
        try:
            while True:
                item = self.results.get_nowait()
                kind = item[0]
                if kind == "loaded":
                    self.loading = False
                    self.write_log(f"โมเดล {item[1]} พร้อมใช้งาน")
                elif kind == "note":
                    self.write_log(item[1])
                elif kind == "load_error":
                    self.loading = False
                    self.write_log(item[1])
                    self.write_log("ตรวจสอบว่าติดตั้ง rembg + onnxruntime แล้ว และต่ออินเทอร์เน็ตตอนโหลดครั้งแรก")
                elif kind == "error":
                    self.busy = False
                    self.write_log(item[1])
                elif kind == "done":
                    self.busy = False
                    self.finish(item[1], item[2])
                self.refresh_status()
        except queue.Empty:
            pass

    def finish(self, result: Image.Image, changed: bool):
        if not changed:
            self.write_log("ไม่พบวัตถุหลัก/ไม่มีพื้นหลังให้ตัด ข้ามไป")
            return
        set_clipboard_image(result)
        self.last_seq = clipboard_sequence()  # กันประมวลผลรูปเดิมวนซ้ำ
        self.processed += 1
        self.count_var.set(f"รูปที่ลบพื้นหลังแล้ว: {self.processed}")
        self.write_log(f"ตัดพื้นหลังแล้ว ({result.width}x{result.height}) พร้อม Paste")


if __name__ == "__main__":
    root = tk.Tk()
    App(root)
    root.mainloop()