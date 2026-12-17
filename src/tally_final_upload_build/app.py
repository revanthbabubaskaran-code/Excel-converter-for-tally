"""Native Windows desktop interface for the report converter."""

from __future__ import annotations

from pathlib import Path
from collections.abc import Callable
import tkinter as tk
from tkinter import filedialog, messagebox, simpledialog, ttk

from tally_final_upload_build.processor import (
    DISCOUNT_HEADERS,
    DOCTOR_HEADERS,
    PAYMENT_HEADERS,
    PAYTM_HEADERS,
    SALES_HEADERS,
    VOUCHER_HEADERS,
    charge_patient_names_by_visit,
    discount_rows,
    doctor_fee_rows,
    make_template_workbook,
    make_workbook,
    muthu_purchase_rows,
    paytm_rows,
    receipt_rows,
    refund_rows,
    sales_rows,
)
from tally_final_upload_build.ui import Appearance, responsive_geometry, scrollable_page


REPORTS = {
    "charge": ("Charge Item Report", "charge item"),
    "doctor": ("Doctor Fees Report", "doctor fee"),
    "advance": ("IP Advance Report", "ip advance"),
    "discount": ("IP Discount Report", "ip discount"),
    "receipt": ("IP Receipt Report", "ip receipt"),
    "refund": ("IP Refund Report", "ip refund"),
    "paytm": ("Card & UPI Payments", "card upi payment"),
}
MUTHU_REPORTS = {"muthu_input": ("Monthly Input Report", "Muthu Pharmacy monthly GST input register")}


class ExcelForTallyApp:
    def __init__(
        self,
        root: tk.Tk,
        on_logout: Callable[[], None] | None = None,
        on_change_profile: Callable[[], None] | None = None,
        on_back: Callable[[], None] | None = None,
        appearance: Appearance | None = None,
        customer_name: str | None = None,
        customer_path: Path | None = None,
    ) -> None:
        self.root = root
        self.on_logout = on_logout
        self.on_change_profile = on_change_profile
        self.on_back = on_back
        self.appearance = appearance or Appearance(root)
        self.customer_name = customer_name
        self.customer_path = customer_path
        self.is_muthu_profile = (customer_name or "").casefold() == "muthu pharmacy"
        self.reports = MUTHU_REPORTS if self.is_muthu_profile else REPORTS
        self.root.title(
            f"Tally Input Generator — {customer_name}"
            if customer_name
            else "Tally Input Generator — Pharmaceuticals & Medicals"
        )
        responsive_geometry(self.root, 980, 850)
        self.paths: dict[str, Path] = {}
        self.file_labels: dict[str, ttk.Label] = {}

        outer = scrollable_page(root, self.appearance.colors["bg"])
        outer.configure(padding=(24, 20, 24, 20))
        self.appearance.brand_header(outer)
        heading = ttk.Frame(outer)
        heading.pack(fill="x")
        if self.on_back is not None:
            ttk.Button(heading, text="Back", command=self.on_back).pack(
                side="right", anchor="e", padx=(8, 0)
            )
        if self.on_change_profile is not None:
            ttk.Button(heading, text="Home", command=self.on_change_profile).pack(
                side="right", anchor="e", padx=(8, 0)
            )
        if self.on_logout is not None:
            ttk.Button(heading, text="Log out", command=self.on_logout).pack(side="right", anchor="e")
        description = (
            "Upload this month’s GST Input Register. It will be converted to Purchase vouchers using Muthu Pharmacy’s Tally template."
            if self.is_muthu_profile
            else (
                f"Customer: {customer_name}. Choose the Pharmaceuticals & Medicals Excel reports and create one workbook in the sample format."
                if customer_name
                else "Choose the Pharmaceuticals & Medicals Excel reports and create one workbook in the sample format."
            )
        )
        ttk.Label(
            outer,
            text=description,
            style="Sub.TLabel",
            wraplength=700,
        ).pack(anchor="w", pady=(5, 16))

        upload_heading = "Monthly input report" if self.is_muthu_profile else "Excel reports (select one or more)"
        ttk.Label(outer, text=upload_heading, font=self.appearance.font(12, "bold")).pack(
            anchor="w", pady=(0, 8)
        )
        reports_card = ttk.Frame(outer, style="Card.TFrame", padding=(14, 6, 14, 8))
        reports_card.pack(fill="x")
        for key, (title, _) in self.reports.items():
            row = ttk.Frame(reports_card, style="Card.TFrame")
            row.pack(fill="x", pady=5)
            ttk.Label(row, text=title, style="Card.TLabel").pack(anchor="w", pady=(0, 2))
            controls = ttk.Frame(row, style="Card.TFrame")
            controls.pack(fill="x")
            file_label = ttk.Label(controls, text="No file selected", style="Path.TLabel", anchor="w", wraplength=650)
            file_label.pack(side="left", fill="x", expand=True, padx=(0, 8))
            self.file_labels[key] = file_label
            ttk.Button(controls, text="Browse…", command=lambda report_key=key: self.choose_file(report_key)).pack(side="right")

        footer = ttk.Frame(outer)
        footer.pack(fill="x", pady=(12, 0))
        ttk.Label(footer, text="All file processing happens locally on this computer.", style="Sub.TLabel").pack(anchor="w")

        bottom = ttk.Frame(outer)
        bottom.pack(fill="x", side="bottom", pady=(14, 0))
        self.status = ttk.Label(bottom, text="Select one or more reports to continue.", style="Sub.TLabel")
        self.status.pack(side="left", fill="x", expand=True)
        self.generate_button = ttk.Button(
            bottom, text="Create output workbook", style="Accent.TButton", command=self.create_output
        )
        self.generate_button.pack(side="right")
        self.update_ready_state()

    def choose_file(self, key: str) -> None:
        initialdir = None
        if self.customer_path is not None:
            input_root = self.customer_path / "01 - Input Files"
            edited = input_root / "Edited Input Files"
            source = input_root / "Source Files - Original Unverified"
            candidates = (
                (source, edited, input_root, self.customer_path)
                if self.is_muthu_profile
                else (edited, source, input_root, self.customer_path)
            )
            initialdir = next((str(path) for path in candidates if path.is_dir()), None)
        path = filedialog.askopenfilename(
            parent=self.root,
            title=f"Choose {self.reports[key][0]}",
            initialdir=initialdir,
            filetypes=[("Excel workbooks", "*.xls *.xlsx"), ("All files", "*.*")],
        )
        if not path:
            return
        self.paths[key] = Path(path)
        self.file_labels[key].configure(text=self.paths[key].name)
        self.update_ready_state()

    def update_ready_state(self) -> None:
        self.generate_button.configure(state="normal" if self.paths else "disabled")
        self.status.configure(
            text=(
                "Monthly input report selected."
                if self.is_muthu_profile and self.paths
                else f"{len(self.paths)} of {len(self.reports)} reports selected."
                if self.paths
                else "Select the monthly input report to continue."
                if self.is_muthu_profile
                else "Select one or more reports to continue."
            )
        )

    def create_output(self) -> None:
        if self.is_muthu_profile:
            self.create_muthu_output()
            return

        first_paytm_rec_no: str | None = None
        if "paytm" in self.paths:
            first_paytm_rec_no = simpledialog.askstring(
                "First Paytm Rec No",
                "Enter the first Rec No (for example, PAYTM01720):",
                initialvalue="PAYTM01720",
                parent=self.root,
            )
            if first_paytm_rec_no is None:
                return

        if "doctor" in self.paths:
            missing = [REPORTS[key][0] for key in ("charge", "discount") if key not in self.paths]
            if missing:
                messagebox.showerror(
                    "Doctor Fees inputs required",
                    "Doctor Fees needs these reports to apply your rules:\n\n" + "\n".join(missing),
                    parent=self.root,
                )
                return
            first_voucher = simpledialog.askstring(
                "First Doctor Fees Bill Number",
                "Enter the first Bill Number (for example, DOC/0943):",
                initialvalue="DOC/0943",
                parent=self.root,
            )
            if first_voucher is None:
                return

        if "refund" in self.paths and "charge" not in self.paths:
            messagebox.showerror(
                "Auto Payment input required",
                    "Auto Payment uses the Charge Item Report for Visit Number name matching and falls back to the refund report name when no match exists.",
                parent=self.root,
            )
            return

        output_directory = None
        if self.customer_path is not None:
            candidate = self.customer_path / "02 - Tally Output Files"
            if candidate.is_dir():
                output_directory = str(candidate)
        output_path = filedialog.asksaveasfilename(
            parent=self.root,
            title="Save formatted output workbook",
            defaultextension=".xlsx",
            initialfile="Tally_Output.xlsx",
            initialdir=output_directory,
            filetypes=[("Excel workbook", "*.xlsx")],
        )
        if not output_path:
            return
        destination = Path(output_path)
        if destination.exists() and not messagebox.askyesno(
            "Replace existing workbook?",
            f"{destination.name} already exists. Replace it?",
            parent=self.root,
        ):
            self.status.configure(text="Output was not created.")
            return

        self.generate_button.configure(state="disabled")
        self.status.configure(text="Creating workbook…")
        self.root.update_idletasks()
        try:
            def read(key: str) -> tuple[str, bytes]:
                path = self.paths[key]
                return path.name, path.read_bytes()

            tables: dict[str, tuple[list[str], list[list[object]]]] = {
                "Auto Sales": (SALES_HEADERS, []),
                "Advances": (VOUCHER_HEADERS, []),
                "Receipt": (VOUCHER_HEADERS, []),
                "Discount Allowed": (DISCOUNT_HEADERS, []),
                "Doctor Fees": (DOCTOR_HEADERS, []),
                "Auto Payment": (PAYMENT_HEADERS, []),
                "Paytm": (PAYTM_HEADERS, []),
            }
            row_counts: dict[str, int] = {}
            charge_payload: bytes | None = None
            charge_filename: str | None = None
            if "charge" in self.paths:
                name, payload = read("charge")
                charge_payload, charge_filename = payload, name
                rows = sales_rows(name, payload)
                tables["Auto Sales"] = (SALES_HEADERS, rows)
                row_counts["Auto Sales"] = len(rows)
            if "advance" in self.paths:
                name, payload = read("advance")
                rows = receipt_rows(name, payload)
                tables["Advances"] = (VOUCHER_HEADERS, rows)
                row_counts["Advances"] = len(rows)
            if "receipt" in self.paths:
                name, payload = read("receipt")
                rows = receipt_rows(name, payload)
                tables["Receipt"] = (VOUCHER_HEADERS, rows)
                row_counts["Receipt"] = len(rows)
            if "discount" in self.paths:
                name, payload = read("discount")
                rows = discount_rows(name, payload)
                tables["Discount Allowed"] = (DISCOUNT_HEADERS, rows)
                row_counts["Discount Allowed"] = len(rows)
            if "doctor" in self.paths:
                name, payload = read("doctor")
                rows = doctor_fee_rows(
                    name,
                    payload,
                    voucher_start=first_voucher,
                )
                tables["Doctor Fees"] = (DOCTOR_HEADERS, rows)
                row_counts["Doctor Fees"] = len(rows)
            if "refund" in self.paths:
                name, payload = read("refund")
                if charge_payload is None or charge_filename is None:
                    raise ValueError(
                        "Auto Payment uses the Charge Item Report for Visit Number name matching and falls back to the refund report name when no match exists."
                    )
                patient_names = charge_patient_names_by_visit(charge_filename, charge_payload)
                rows = refund_rows(name, payload, charge_patient_names=patient_names)
                tables["Auto Payment"] = (PAYMENT_HEADERS, rows)
                row_counts["Auto Payment"] = len(rows)
            if "paytm" in self.paths:
                name, payload = read("paytm")
                rows = paytm_rows(name, payload, first_rec_no=first_paytm_rec_no or "")
                tables["Paytm"] = (PAYTM_HEADERS, rows)
                row_counts["Paytm"] = len(rows)
            destination.parent.mkdir(parents=True, exist_ok=True)
            destination.write_bytes(make_workbook(tables))
            summary = "\n".join(f"{sheet}: {count} rows" for sheet, count in row_counts.items())
            if not summary:
                summary = "No source rows were found in the selected reports."
            self.status.configure(text=f"Saved workbook: {destination}")
            messagebox.showinfo(
                "Output workbook created",
                f"The formatted workbook was saved to:\n{destination}\n\n{summary}",
                parent=self.root,
            )
        except Exception as exc:
            self.status.configure(text="Could not create the workbook.")
            messagebox.showerror("Workbook creation failed", str(exc), parent=self.root)
        finally:
            self.update_ready_state()

    def create_muthu_output(self) -> None:
        input_path = self.paths.get("muthu_input")
        if input_path is None:
            messagebox.showerror("Input report required", "Select the monthly input report first.", parent=self.root)
            return
        if self.customer_path is None:
            messagebox.showerror("Customer folder unavailable", "The Muthu Pharmacy folder could not be found.", parent=self.root)
            return

        template_path = self.customer_path / "02 - Tally Output Files" / "Muthu Pharmacy SALES - Copy.xlsx"
        if not template_path.is_file():
            messagebox.showerror("Tally template unavailable", f"The output template was not found at:\n{template_path}", parent=self.root)
            return

        output_directory = self.customer_path / "02 - Tally Output Files"
        output_path = filedialog.asksaveasfilename(
            parent=self.root,
            title="Save Muthu Pharmacy Purchase output",
            defaultextension=".xlsx",
            initialfile="Muthu Pharmacy Purchase Output.xlsx",
            initialdir=str(output_directory),
            filetypes=[("Excel workbook", "*.xlsx")],
        )
        if not output_path:
            return
        destination = Path(output_path)
        if destination.exists() and not messagebox.askyesno(
            "Replace existing workbook?",
            f"{destination.name} already exists. Replace it?",
            parent=self.root,
        ):
            self.status.configure(text="Output was not created.")
            return

        self.generate_button.configure(state="disabled")
        self.status.configure(text="Creating Muthu Pharmacy purchase workbook…")
        self.root.update_idletasks()
        try:
            rows = muthu_purchase_rows(input_path.name, input_path.read_bytes())
            output_bytes = make_template_workbook(template_path, {"Vouchers": rows})
            destination.parent.mkdir(parents=True, exist_ok=True)
            destination.write_bytes(output_bytes)
            voucher_count = len({str(row[1]) for row in rows})
            self.status.configure(text=f"Saved workbook: {destination}")
            messagebox.showinfo(
                "Output workbook created",
                f"Purchase vouchers were saved to:\n{destination}\n\n{voucher_count} invoices, {len(rows)} tax lines.",
                parent=self.root,
            )
        except Exception as exc:
            self.status.configure(text="Could not create the workbook.")
            messagebox.showerror("Workbook creation failed", str(exc), parent=self.root)
        finally:
            self.update_ready_state()


def main() -> None:
    from tally_final_upload_build.login import main as login_main

    login_main()


if __name__ == "__main__":
    main()
