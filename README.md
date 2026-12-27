# QuickBooks to IRIS trial balance

Turns a QuickBooks Online trial balance into a CSV you can import into IRIS.

It's for UK accountants who are fed up of remapping codes by hand at year end.

## What it does

- Reads the trial balance you export from QuickBooks (Excel or CSV).
- Matches each account to an IRIS code.
- Strips special characters from the descriptions.
- Writes a three column CSV: account, description, amount.

It stops and tells you if the trial balance is out, or if an account has no code. It won't guess.

## Try it

You need Python 3.8 or later.

```
pip install -r requirements.txt
python qb_to_iris.py examples/sample_tb.csv --codes examples/sample_client_codes.csv
```

The sample company is made up. You should get the same as `examples/sample_output.csv`.

## Use it on a client

1. Export the trial balance from QuickBooks to Excel.
2. Run `python qb_to_iris.py "Client TB.xlsx"`.
3. If it lists accounts with no code, add them to a CSV like `examples/sample_client_codes.csv`.
4. Run it again with `--codes your_codes.csv`.
5. Check the file, then import it into IRIS.

## Codes files

| Column | What goes in it |
|---|---|
| account | The QuickBooks account name, exactly as it shows |
| code | The IRIS code. `27`, or `966/1` with a sub code |
| description | Heading used for codes with a sub code |
| name_line | Optional. The director's name, for director loan lines |

Your codes override the starter list. Fixed assets and director's loans aren't in the starter list, because they change by client.

**Check the codes against your own IRIS chart first.** Charts differ between firms and entity types. The starter list is a starting point, not advice.

## Keep client data out

Don't put real client files in issues or pull requests. The `.gitignore` blocks most spreadsheets, but check before you commit.

## Help out

Got more codes, or found a bug? Open an issue or a pull request. Run the tests first:

```
python -m unittest discover tests
```

## Licence

MIT. Not connected to or endorsed by IRIS Software or Intuit.
