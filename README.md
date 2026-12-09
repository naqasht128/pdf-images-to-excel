# PDF / Images to Excel (PaddleOCR 3.x)

Extracts tables from PDFs and images using PaddleOCR 3.x (`PP-StructureV3` with coordinate-based fallback) and exports them to Excel (`.xlsx`) while preserving table structure, merged cells, and text formatting (`@`) on long numbers (11+ digits such as `ICCID` and `MSISDN`).

## Launch the Desktop UI

```powershell
cd D:\Projects\pdf-images-to-excel
.\paddle_env\Scripts\python.exe app.py
```

In the UI you can:
- Add individual **Images / PDFs** or an entire **Folder** (or paste a path)
- Choose the destination `.xlsx` file path
- Toggle whether to combine all tables into one sheet or create a separate sheet per page/image
- Click **Start Processing** and then **Open Output Excel**

## CLI Starter Script

You can also run the original starter script:

```powershell
.\paddle_env\Scripts\python.exe extract_to_excel.py
```
