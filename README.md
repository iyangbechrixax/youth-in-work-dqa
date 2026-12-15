# Youth in Work register quality checks

This portfolio demo shows how a monitoring team can reconcile farmer, transition and farm worker registers before reporting. The inputs are entirely synthetic.

## Run the demo

```sh
python -m pip install -r requirements.txt
python dqa.py
```

The workbook is written to `output/Youth_in_Work_DQA_Demo.xlsx`. The GitHub Actions workflow runs the same commands on pushes or on manual dispatch and uploads the workbook as a run artifact. Open a successful run under **Actions** to download the workbook.

## Read the workbook

| Sheet | Contents |
| --- | --- |
| Summary | Total rows, unique IDs, passing rows and review rows by implementing partner (IP), sub-implementing partner (SIP) and register |
| YOF, TRANSITION and WORKER exceptions | Source records and one line per issue, including participant or linked farmer details |
| YOF without transition | One row per scoped farmer ID with no corresponding transition entry |
| YOF without workers | One row per scoped farmer ID with no corresponding worker upload |

## Demo rules

- IDs are compared within IP and SIP. Comparison ignores case and extra whitespace. IDs remain text and leading zeros are significant.
- All supplied fields are mandatory for this demo. The transition register assumes one row per farmer. Worker uniqueness uses worker ID. Unique ID counts exclude incomplete keys, and every row with zero findings counts as passing.
- An upload with a matching scoped farmer ID counts as present even if its own row needs review. A missing upload indicates a gap in the supplied registers. Employment status requires verification.
- The full exceptions sheets retain all conflicting and duplicate rows. The two farmer follow-up lists show the first source occurrence for each scoped farmer ID.
- The public workflow uses the bundled sample CSVs. Production use requires mapping actual export columns, agreeing the rules with programme owners, and running in an approved environment.
