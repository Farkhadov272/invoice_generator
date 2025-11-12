# invoice_generator.py
from abc import ABC, abstractmethod
from datetime import datetime
import os

# Optional dependencies: pandas and reportlab
# Install them if you need PDF/Excel:
# pip install pandas openpyxl reportlab

try:
    import pandas as pd
except Exception:
    pd = None

try:
    from reportlab.lib.pagesizes import A4
    from reportlab.pdfgen import canvas
except Exception:
    canvas = None


class InvoiceGenerator(ABC):
    def __init__(self, client_name: str, items: list[tuple[str, float]], invoice_id: str = None):
        """
        items: list of tuples (item_name, price)
        """
        self.client_name = client_name
        self.items = items
        self.created = datetime.now()
        self.invoice_id = invoice_id or self.created.strftime("%Y%m%d%H%M%S")

    def calculate_total(self) -> float:
        total = 0.0
        for name, price in self.items:
            total += float(price)
        return total

    @abstractmethod
    def generate_invoice(self, out_dir: str = ".") -> str:
        """
        Generate the invoice file and return the path to the file.
        """
        pass


class GenHTML(InvoiceGenerator):
    def generate_invoice(self, out_dir: str = ".") -> str:
        os.makedirs(out_dir, exist_ok=True)
        filename = f"invoice_{self.invoice_id}.html"
        path = os.path.join(out_dir, filename)

        rows_html = ""
        for name, price in self.items:
            rows_html += f"<tr><td>{name}</td><td style='text-align:right'>{price:.2f}</td></tr>\n"

        total = self.calculate_total()

        html = f"""<!doctype html>
<html>
<head>
  <meta charset="utf-8"/>
  <title>Invoice {self.invoice_id}</title>
  <style>
    body {{ font-family: Arial, sans-serif; max-width:800px; margin:30px; }}
    table {{ width:100%; border-collapse: collapse; }}
    td, th {{ padding:8px; border-bottom:1px solid #ddd; }}
    .right {{ text-align: right; }}
    .total {{ font-weight: bold; }}
  </style>
</head>
<body>
  <h2>Invoice</h2>
  <p>Client: {self.client_name}<br/>Date: {self.created.strftime("%Y-%m-%d %H:%M:%S")}</p>
  <table>
    <thead><tr><th>Item</th><th class="right">Price (USD)</th></tr></thead>
    <tbody>
      {rows_html}
      <tr class="total"><td>Total</td><td class="right">{total:.2f}</td></tr>
    </tbody>
  </table>
</body>
</html>"""

        with open(path, "w", encoding="utf-8") as f:
            f.write(html)
        return path


class GenExcel(InvoiceGenerator):
    def generate_invoice(self, out_dir: str = ".") -> str:
        if pd is None:
            raise RuntimeError("pandas is required to generate Excel files. Install with: pip install pandas openpyxl")

        os.makedirs(out_dir, exist_ok=True)
        filename = f"invoice_{self.invoice_id}.xlsx"
        path = os.path.join(out_dir, filename)

        df = pd.DataFrame(self.items, columns=["Item", "Price"])
        total = self.calculate_total()
        # append total row
        df_total = pd.DataFrame([["Total", total]], columns=["Item", "Price"])
        df_out = pd.concat([df, df_total], ignore_index=True)

        df_out.to_excel(path, index=False)
        return path


class GenPDF(InvoiceGenerator):
    def generate_invoice(self, out_dir: str = ".") -> str:
        if canvas is None:
            raise RuntimeError("reportlab is required to generate PDF files. Install with: pip install reportlab")

        os.makedirs(out_dir, exist_ok=True)
        filename = f"invoice_{self.invoice_id}.pdf"
        path = os.path.join(out_dir, filename)

        c = canvas.Canvas(path, pagesize=A4)
        width, height = A4
        margin = 50
        y = height - margin

        c.setFont("Helvetica-Bold", 18)
        c.drawString(margin, y, "Invoice")
        c.setFont("Helvetica", 10)
        y -= 20
        c.drawString(margin, y, f"Client: {self.client_name}")
        c.drawString(width - margin - 200, y, f"Date: {self.created.strftime('%Y-%m-%d %H:%M:%S')}")
        y -= 30

        # header
        c.setFont("Helvetica-Bold", 12)
        c.drawString(margin, y, "Item")
        c.drawString(width - margin - 100, y, "Price (USD)")
        y -= 12
        c.line(margin, y, width - margin, y)
        y -= 18

        c.setFont("Helvetica", 11)
        for name, price in self.items:
            if y < 80:  # new page
                c.showPage()
                y = height - margin
            c.drawString(margin, y, str(name))
            c.drawRightString(width - margin, y, f"{price:.2f}")
            y -= 18

        y -= 6
        total = self.calculate_total()
        c.setFont("Helvetica-Bold", 12)
        c.drawString(margin, y, "Total")
        c.drawRightString(width - margin, y, f"{total:.2f}")

        c.showPage()
        c.save()
        return path


def collect_from_terminal() -> tuple[str, list[tuple[str, float]]]:
    client_name = input("Enter the client name: ").strip()
    items = []
    print("Enter items. Type 'exit' as item name to stop.")
    while True:
        name = input("Item name: ").strip()
        if name.lower() == "exit":
            break
        try:
            price_str = input("Price (e.g. 12.50): ").strip()
            price = float(price_str)
        except ValueError:
            print("Price must be a number. Try again.")
            continue
        items.append((name, price))
    return client_name, items


def main():
    print("Invoice generator - outputs: HTML, Excel (xlsx), PDF (optional).")
    client_name, items = collect_from_terminal()
    if not client_name:
        client_name = "Unknown client"
    if not items:
        print("No items entered. Exiting.")
        return

    out_dir = "invoices"
    os.makedirs(out_dir, exist_ok=True)

    # generate HTML
    html = GenHTML(client_name, items)
    html_path = html.generate_invoice(out_dir)
    print("HTML saved to:", html_path)

    # generate Excel (if pandas available)
    try:
        excel = GenExcel(client_name, items)
        excel_path = excel.generate_invoice(out_dir)
        print("Excel saved to:", excel_path)
    except RuntimeError as e:
        print("Excel skipped:", e)

    # generate PDF (if reportlab available)
    try:
        pdf = GenPDF(client_name, items)
        pdf_path = pdf.generate_invoice(out_dir)
        print("PDF saved to:", pdf_path)
    except RuntimeError as e:
        print("PDF skipped:", e)


if __name__ == "__main__":
    main()














