# Invoice review with Hermes

The invoice bills for 10 cartons of paper bags. The signed delivery slip records 8 received and 2 on backorder. Should you approve the invoice? This demo compares three records, flags the paper bags for review, and drafts a question about how the backorder will be billed. The packing tape matches.

[Watch the 24-second walkthrough](invoice-demo.mp4) · [Inspect the review spreadsheet](results/invoice-review.xlsx) · [Read the unsent draft](results/supplier-draft.eml)

## Run it

From the project folder, with Python 3.12 or newer:

```sh
python3 -m venv .venv
. .venv/bin/activate
python -m pip install -r requirements.txt
python review.py inputs fresh-results
```

Open `fresh-results/invoice-review.xlsx` and follow the references to the order row, delivery slip page/line, and invoice attachment page/line. Read `supplier-draft.eml` in a text editor. It has no recipient. The command requires a new output folder each time.

**Try changing an input:** Copy `inputs` to `changed-inputs`. In the copy of `orders.xlsx`, change `Orders!E4` (packing tape) from 4 to 5. Run `python review.py changed-inputs changed-results`. The tape now shows **HOLD**: 5 ordered, 4 received, 4 billed. A hold asks for review; it doesn't mean the supplier made a mistake.

## Use it with Hermes

Open this folder in a Hermes session with file and terminal access. After installing the dependencies, ask:

> Run the included invoice check on `inputs` in a new output folder. Show me which item needs review and the source for each number. Open the supplier draft so I can review it. Don't send anything or approve payment.

The check itself is deterministic Python. `python demo.py 8765` serves the optional walkthrough at http://127.0.0.1:8765. The video shows that local demo, not Hermes Desktop. The sample uses a saved invoice email, a purchase-order workbook and a signed, text-based delivery PDF. It supports the included layouts, not arbitrary invoices or scanned documents.

## Verify

```sh
python test_review.py
python verify.py
```

The checks reopen the outputs, trace both line items to their sources, and verify that changing units stops the comparison. No accounts or keys required.
