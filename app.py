import os
from datetime import datetime
import tkinter as tk
from tkinter import messagebox

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

try:
    import winsound
except ImportError:  # pragma: no cover
    winsound = None


APP_TITLE = "Barcode Serial Collector"
OUTPUT_DIR = "output"
BATCH_SIZE = 10
TABLE_HEADER_ROW = 7
TABLE_DATA_START_ROW = 8


current_serials = []
all_serials = set()
saved_batches = []
current_batch_no = 1


def ensure_output_exists():
    os.makedirs(OUTPUT_DIR, exist_ok=True)


def beep():
    if winsound:
        winsound.Beep(1500, 700)
    else:
        root.bell()


def normalize_serial(raw_value):
    serial = raw_value.strip()
    if not serial:
        return ""
    if len(serial) == 1:
        return ""
    return serial[1:]


def get_header_values():
    values = {
        "so_number": entry_so.get().strip(),
        "delivery_date": entry_date.get().strip(),
        "carrier": entry_carrier.get().strip(),
        "carrier_ref": entry_carrier_ref.get().strip(),
        "sku": entry_sku.get().strip(),
        "unit": entry_unit.get().strip() or "1",
        "quality": entry_quality.get().strip(),
        "coo": entry_coo.get().strip(),
        "mac_1": entry_mac1.get().strip(),
        "mac_2": entry_mac2.get().strip(),
        "location_prefix": entry_location_prefix.get().strip().upper(),
    }
    return values


def validate_main_fields():
    values = get_header_values()

    required_messages = [
        ("so_number", "SO Number cannot be empty."),
        ("delivery_date", "Delivery Date cannot be empty."),
        ("carrier", "Carrier cannot be empty."),
        ("carrier_ref", "Carrier Ref cannot be empty."),
        ("sku", "SKU cannot be empty."),
        ("location_prefix", "Location prefix cannot be empty."),
    ]

    for key, error_message in required_messages:
        if not values[key]:
            messagebox.showwarning("Missing Info", error_message)
            return None

    return values


def get_current_location_code():
    prefix = entry_location_prefix.get().strip().upper()
    if not prefix:
        return "-"
    return f"{prefix}B{current_batch_no}"


def clear_barcode_entry():
    entry_barcode.delete(0, tk.END)
    entry_barcode.focus_set()


def update_serial_list():
    listbox.delete(0, tk.END)
    for index, serial in enumerate(current_serials, start=1):
        listbox.insert(tk.END, f"{index}. {serial}")


def update_status():
    count = len(current_serials)
    counter_label.config(text=f"{count} / {BATCH_SIZE}")
    batch_label.config(
        text=f"Active Block: B{current_batch_no} | Next Location: {get_current_location_code()}"
    )
    summary_label.config(
        text=f"Saved blocks: {len(saved_batches)} | Total serials: {len(all_serials)}"
    )

    if count == BATCH_SIZE:
        btn_save_batch.config(
            state="normal",
            bg="#2e8b57",
            fg="white",
            activebackground="#2e8b57",
            activeforeground="white",
        )
        status_hint_label.config(
            text="10/10 complete. Click Save Block to store this batch.",
            fg="#2e8b57",
        )
        barcode_frame.config(bg="#dff6dd")
    else:
        btn_save_batch.config(
            state="disabled",
            bg="#d9d9d9",
            fg="#666666",
            disabledforeground="#666666",
            activebackground="#d9d9d9",
            activeforeground="#666666",
        )
        status_hint_label.config(
            text="Save Block is enabled only after 10 serials are scanned.",
            fg="#666666",
        )
        barcode_frame.config(bg=root.cget("bg"))


def refresh_ui():
    update_serial_list()
    update_status()


def add_serial(event=None):
    raw_serial = entry_barcode.get()
    serial = normalize_serial(raw_serial)

    if not raw_serial.strip():
        return

    if not serial:
        messagebox.showwarning(
            "Invalid Serial",
            "The scanned value is too short. After removing the first character, nothing remains.",
        )
        clear_barcode_entry()
        return

    if len(current_serials) >= BATCH_SIZE:
        messagebox.showinfo(
            "Block Full",
            "This 10-item block is full. Click Save Block to continue.",
        )
        clear_barcode_entry()
        return

    if serial in current_serials:
        messagebox.showwarning("Duplicate", f"This serial is already in the current block:\n{serial}")
        clear_barcode_entry()
        return

    if serial in all_serials:
        messagebox.showwarning("Duplicate", f"This serial was already scanned before:\n{serial}")
        clear_barcode_entry()
        return

    current_serials.append(serial)
    all_serials.add(serial)
    refresh_ui()
    clear_barcode_entry()

    if len(current_serials) == BATCH_SIZE:
        beep()
        messagebox.showinfo(
            "Block Ready",
            f"10 serials completed.\nThis block will use Location {get_current_location_code()}.",
        )


def remove_last():
    if not current_serials:
        return

    removed_serial = current_serials.pop()
    all_serials.discard(removed_serial)
    refresh_ui()
    clear_barcode_entry()


def save_current_batch():
    global current_batch_no

    if len(current_serials) != BATCH_SIZE:
        messagebox.showwarning("Missing Serials", "Save Block requires exactly 10 serials.")
        return

    values = validate_main_fields()
    if not values:
        return

    batch_record = {
        "batch_no": current_batch_no,
        "location": f"{values['location_prefix']}B{current_batch_no}",
        "serials": current_serials.copy(),
        "headers": values,
    }
    saved_batches.append(batch_record)

    current_serials.clear()
    current_batch_no += 1
    refresh_ui()
    clear_barcode_entry()

    messagebox.showinfo(
        "Block Saved",
        f"Block {batch_record['location']} is stored in memory.\nYou can continue scanning the next 10 serials.",
    )


def write_excel_file():
    if not saved_batches:
        messagebox.showwarning("No Data", "There are no saved 10-item blocks.")
        return None

    ensure_output_exists()

    first_headers = saved_batches[0]["headers"]
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Packing List"

    thin = Side(style="thin", color="000000")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    header_fill = PatternFill(fill_type="solid", fgColor="D9EAF7")
    section_fill = PatternFill(fill_type="solid", fgColor="F2F2F2")
    title_font = Font(size=14, bold=True)
    bold_font = Font(bold=True)

    sheet["A1"] = "Packing List"
    sheet["A1"].font = title_font

    top_fields = [
        ("A2", "SO Number", "B2", first_headers["so_number"]),
        ("D2", "Delivery Date", "E2", first_headers["delivery_date"]),
        ("A3", "Carrier", "B3", first_headers["carrier"]),
        ("D3", "Carrier Ref", "E3", first_headers["carrier_ref"]),
    ]

    for label_cell, label_text, value_cell, value_text in top_fields:
        sheet[label_cell] = label_text
        sheet[label_cell].font = bold_font
        sheet[label_cell].fill = section_fill
        sheet[label_cell].border = border
        sheet[value_cell] = value_text
        sheet[value_cell].border = border

    headers = [
        "SKU",
        "Unit",
        "Serial",
        "Quality",
        "COO",
        "MAC Address",
        "MAC Address 2",
        "Location",
    ]

    for column_index, header_text in enumerate(headers, start=1):
        cell = sheet.cell(row=TABLE_HEADER_ROW, column=column_index, value=header_text)
        cell.font = bold_font
        cell.fill = header_fill
        cell.border = border
        cell.alignment = Alignment(horizontal="center")

    current_row = TABLE_DATA_START_ROW
    for batch in saved_batches:
        values = batch["headers"]
        for serial in batch["serials"]:
            row_values = [
                values["sku"],
                values["unit"],
                serial,
                values["quality"],
                values["coo"],
                values["mac_1"],
                values["mac_2"],
                batch["location"],
            ]

            for column_index, value in enumerate(row_values, start=1):
                cell = sheet.cell(row=current_row, column=column_index, value=value)
                cell.border = border
                if column_index in (2, 4):
                    cell.alignment = Alignment(horizontal="center")
            current_row += 1

    widths = {
        "A": 24,
        "B": 10,
        "C": 24,
        "D": 14,
        "E": 18,
        "F": 18,
        "G": 18,
        "H": 18,
    }
    for col, width in widths.items():
        sheet.column_dimensions[col].width = width

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    filename = f"{first_headers['so_number']}_{timestamp}.xlsx"
    save_path = os.path.join(OUTPUT_DIR, filename)
    workbook.save(save_path)
    return os.path.abspath(save_path)


def finish_process():
    if current_serials:
        answer = messagebox.askyesno(
            "Incomplete Block",
            "There are unsaved serials in the active block.\nThey will NOT be written. Finish anyway?",
        )
        if not answer:
            return

    save_path = write_excel_file()
    if not save_path:
        return

    messagebox.showinfo("Excel Ready", f"Single file created:\n{save_path}")
    root.destroy()


root = tk.Tk()
root.title(APP_TITLE)
root.geometry("820x560")
root.resizable(False, False)

outer_frame = tk.Frame(root)
outer_frame.pack(fill="both", expand=True)

canvas = tk.Canvas(outer_frame, highlightthickness=0)
scrollbar = tk.Scrollbar(outer_frame, orient="vertical", command=canvas.yview)
scrollable_frame = tk.Frame(canvas)

scrollable_frame.bind(
    "<Configure>",
    lambda event: canvas.configure(scrollregion=canvas.bbox("all")),
)

canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
canvas.configure(yscrollcommand=scrollbar.set)

canvas.pack(side="left", fill="both", expand=True)
scrollbar.pack(side="right", fill="y")


def on_mousewheel(event):
    canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")


canvas.bind_all("<MouseWheel>", on_mousewheel)

frame_top = tk.LabelFrame(scrollable_frame, text="Order Info", padx=10, pady=8)
frame_top.pack(fill="x", padx=10, pady=8)

tk.Label(frame_top, text="SO Number").grid(row=0, column=0, padx=6, pady=6, sticky="e")
entry_so = tk.Entry(frame_top, width=24)
entry_so.grid(row=0, column=1, padx=6, pady=6)

tk.Label(frame_top, text="Delivery Date").grid(row=0, column=2, padx=6, pady=6, sticky="e")
entry_date = tk.Entry(frame_top, width=24)
entry_date.grid(row=0, column=3, padx=6, pady=6)
entry_date.insert(0, datetime.now().strftime("%d/%m/%Y %H:%M"))

tk.Label(frame_top, text="Carrier").grid(row=1, column=0, padx=6, pady=6, sticky="e")
entry_carrier = tk.Entry(frame_top, width=24)
entry_carrier.grid(row=1, column=1, padx=6, pady=6)

tk.Label(frame_top, text="Carrier Ref").grid(row=1, column=2, padx=6, pady=6, sticky="e")
entry_carrier_ref = tk.Entry(frame_top, width=24)
entry_carrier_ref.grid(row=1, column=3, padx=6, pady=6)

frame_defaults = tk.LabelFrame(scrollable_frame, text="Fixed Column Values", padx=10, pady=8)
frame_defaults.pack(fill="x", padx=10, pady=(0, 8))

tk.Label(frame_defaults, text="SKU").grid(row=0, column=0, padx=6, pady=6, sticky="e")
entry_sku = tk.Entry(frame_defaults, width=24)
entry_sku.grid(row=0, column=1, padx=6, pady=6)

tk.Label(frame_defaults, text="Unit").grid(row=0, column=2, padx=6, pady=6, sticky="e")
entry_unit = tk.Entry(frame_defaults, width=12)
entry_unit.grid(row=0, column=3, padx=6, pady=6, sticky="w")
entry_unit.insert(0, "1")

tk.Label(frame_defaults, text="Quality").grid(row=0, column=4, padx=6, pady=6, sticky="e")
entry_quality = tk.Entry(frame_defaults, width=16)
entry_quality.grid(row=0, column=5, padx=6, pady=6)

tk.Label(frame_defaults, text="COO").grid(row=1, column=0, padx=6, pady=6, sticky="e")
entry_coo = tk.Entry(frame_defaults, width=24)
entry_coo.grid(row=1, column=1, padx=6, pady=6)

tk.Label(frame_defaults, text="MAC Address").grid(row=1, column=2, padx=6, pady=6, sticky="e")
entry_mac1 = tk.Entry(frame_defaults, width=24)
entry_mac1.grid(row=1, column=3, padx=6, pady=6)

tk.Label(frame_defaults, text="MAC Address 2").grid(row=1, column=4, padx=6, pady=6, sticky="e")
entry_mac2 = tk.Entry(frame_defaults, width=16)
entry_mac2.grid(row=1, column=5, padx=6, pady=6)

tk.Label(frame_defaults, text="Location Prefix").grid(row=2, column=0, padx=6, pady=6, sticky="e")
entry_location_prefix = tk.Entry(frame_defaults, width=24)
entry_location_prefix.grid(row=2, column=1, padx=6, pady=6)

barcode_frame = tk.LabelFrame(scrollable_frame, text="Barcode Scan", padx=10, pady=8)
barcode_frame.pack(fill="x", padx=10, pady=(0, 8))

tk.Label(
    barcode_frame,
    text="The first character of the scanned barcode is removed automatically; the rest is used as Serial.",
    font=("Segoe UI", 9),
).pack(anchor="w")

entry_barcode = tk.Entry(barcode_frame, width=48, font=("Consolas", 16))
entry_barcode.pack(anchor="w", pady=8)
entry_barcode.bind("<Return>", add_serial)

counter_label = tk.Label(scrollable_frame, text=f"0 / {BATCH_SIZE}", font=("Segoe UI", 16, "bold"), fg="#0057b8")
counter_label.pack()

batch_label = tk.Label(scrollable_frame, text="Active Block: B1 | Next Location: -", font=("Segoe UI", 11, "bold"))
batch_label.pack(pady=(4, 0))

summary_label = tk.Label(scrollable_frame, text="Saved blocks: 0 | Total serials: 0", font=("Segoe UI", 10))
summary_label.pack(pady=(2, 6))

listbox = tk.Listbox(scrollable_frame, width=88, height=6, font=("Consolas", 10))
listbox.pack(padx=10, pady=4)

frame_buttons = tk.LabelFrame(scrollable_frame, text="Actions", padx=10, pady=8)
frame_buttons.pack(fill="x", padx=10, pady=8)

btn_remove = tk.Button(frame_buttons, text="Remove Last", width=18, command=remove_last)
btn_remove.grid(row=0, column=0, padx=8, pady=4)

btn_save_batch = tk.Button(
    frame_buttons,
    text="Save Block",
    width=16,
    height=1,
    command=save_current_batch,
    state="disabled",
    bg="#d9d9d9",
    fg="#666666",
    disabledforeground="#666666",
)
btn_save_batch.grid(row=0, column=1, padx=8, pady=4)

btn_finish = tk.Button(frame_buttons, text="Finish and Create Excel", width=22, height=1, command=finish_process)
btn_finish.grid(row=0, column=2, padx=8, pady=4)

status_hint_label = tk.Label(
    frame_buttons,
    text="Save Block is enabled only after 10 serials are scanned.",
    font=("Segoe UI", 9),
    fg="#666666",
)
status_hint_label.grid(row=1, column=0, columnspan=3, pady=(8, 0))

help_label = tk.Label(
    scrollable_frame,
    text="Each 10-item block is stored in memory with Save Block. The Excel file is created only when you finish.",
    font=("Segoe UI", 9),
    fg="#555555",
)
help_label.pack(pady=(0, 8))

ensure_output_exists()
root.update_idletasks()
canvas.configure(scrollregion=canvas.bbox("all"))
refresh_ui()
clear_barcode_entry()
root.mainloop()
