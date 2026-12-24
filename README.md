# Orbitra demo trade pack

`demo_trade_pack.py` builds one fictional trade as twelve filled specimen trade documents (PDF) for testing orbitra.trade, plus the values to type into "Add a trade" and, if asked, an answer key for one planted problem.

Every party, issuer and number is invented, and every page is marked SPECIMEN. The documents are test data only, not real trade documents.

## Run it

```
python3 demo_trade_pack.py --company "Your Org" --role buying
```

Requires Python 3.8 or later and reportlab. Run `python3 demo_trade_pack.py --help` for every option, or see the header of the script.

Most people use it through the team prompt, which asks five questions in a Claude chat and runs the script for them.
