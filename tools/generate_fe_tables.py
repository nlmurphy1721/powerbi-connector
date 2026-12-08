"""Generate the simpler Financial Edge NXT tables from Blackbaud's OpenAPI (API reference) files.

Most Financial Edge NXT list endpoints return flat records, so their Power Query types and
Navigator rows can be written straight from the API reference instead of by hand. This script
writes them into Blackbaud/Blackbaud.pq between the two "GENERATED FE TABLES" marker lines,
replacing whatever was there. Tables that need hand-written logic (ledger summaries, journal
entries, bank registers and so on) live elsewhere in Blackbaud.pq and are not touched.

Usage:
    python tools/generate_fe_tables.py --reference "<folder with the API reference .json files>"
"""

import argparse
import json
import re
from pathlib import Path

HERE = Path(__file__).resolve().parent
PQ = HERE.parent / "Blackbaud" / "Blackbaud.pq"
BEGIN = "// ------ BEGIN GENERATED FE TABLES (tools/generate_fe_tables.py) -----"
END = "// ------ END GENERATED FE TABLES -----"

GL, AP, TR, FA, AR, SU = ("branchGeneralLedger", "branchAccountsPayable", "branchTreasury",
                          "branchFixedAssets", "branchReceivables", "branchStatisticalUnits")

# Parents that already exist in Blackbaud.pq: (route, M type name)
EXISTING_PARENTS = {
    "Budget list": ("generalledger/v1/budgets", "BudgetListType", 0),
    "Bank account": ("treasury/v1/bankaccounts", "BankAccountListType", 500),
    "Credit card accounts": ("treasury/v1/creditcardaccounts", "CreditCardAccountType", 500),
}


def T(name, branch, file, path, route, key=None, limit=0, list_field=None, rename=None):
    """A table read straight from one list endpoint."""
    return dict(mode="table", name=name, branch=branch, file=file, path=path, route=route, key=key,
                limit=limit, list_field=list_field, rename=rename or {})


def L(name, branch, file, path, route, parent, parent_id, carry_as, limit=0, rename=None):
    """A table built by calling a per-parent endpoint once for every row of a parent table."""
    return dict(mode="loop", name=name, branch=branch, file=file, path=path, route=route, parent=parent,
                parent_id=parent_id, carry_as=carry_as, limit=limit, rename=rename or {})


def F(name, branch, file, path, route, id_caption, id_source, carry_as, limit=0, list_field=None, rename=None):
    """A function taking one or more parent IDs (for parents with too many rows to loop over)."""
    return dict(mode="func", name=name, branch=branch, file=file, path=path, route=route, id_caption=id_caption,
                id_source=id_source, carry_as=carry_as, limit=limit, list_field=list_field, rename=rename or {})


GLJ, APJ, TRJ, FAJ, ARJ, SUJ = ("general-ledger.json", "accounts-payable.json", "treasury.json",
                                "fas-proxy.json", "receivables.json", "statistical-unit.json")

ENTRIES = [
    # General Ledger lookups and grants
    T("Classes", GL, GLJ, "/classes", "generalledger/v1/classes", key="class_id"),
    T("Journal codes", GL, GLJ, "/journalcodes", "generalledger/v1/journalcodes", key="journal_code_id"),
    T("Project types", GL, GLJ, "/projects/types", "generalledger/v1/projects/types", key="id"),
    T("Project statuses", GL, GLJ, "/projects/statuses", "generalledger/v1/projects/statuses", key="id"),
    T("Project divisions", GL, GLJ, "/projects/divisions", "generalledger/v1/projects/divisions", key="id"),
    T("Project locations", GL, GLJ, "/projects/locations", "generalledger/v1/projects/locations", key="id"),
    T("Project departments", GL, GLJ, "/projects/departments", "generalledger/v1/projects/departments", key="id"),
    T("Account cash flows", GL, GLJ, "/accounts/cashflows", "generalledger/v1/accounts/cashflows", key="cashflow_id"),
    T("Account working capitals", GL, GLJ, "/accounts/workingcapitals", "generalledger/v1/accounts/workingcapitals", key="working_capital_id"),
    T("Grant", GL, GLJ, "/grants", "generalledger/v1/grants", key="grant_id", limit=500),
    T("Grant statuses", GL, GLJ, "/grants/statuses", "generalledger/v1/grants/statuses", key="id"),
    T("Grant types", GL, GLJ, "/grants/types", "generalledger/v1/grants/types", key="id"),
    L("Grant contacts", GL, GLJ, "/grants/{grant_id}/contacts", "generalledger/v1/grants/#{0}/contacts", "Grant", "grant_id", "grant_id"),
    L("Grant projects", GL, GLJ, "/grants/{grant_id}/projects", "generalledger/v1/grants/#{0}/projects", "Grant", "grant_id", "grant_id"),
    L("Budget by account", GL, GLJ, "/budgets/{scenario_id}/accounts", "generalledger/v1/budgets/#{0}/accounts", "Budget list", "budget_scenario_id", "budget_scenario_id", limit=5000),
    L("Budget by project", GL, GLJ, "/budgets/{scenario_id}/projects", "generalledger/v1/budgets/#{0}/projects", "Budget list", "budget_scenario_id", "budget_scenario_id", limit=5000),
    L("Budget by grant", GL, GLJ, "/budgets/{scenario_id}/grants", "generalledger/v1/budgets/#{0}/grants", "Budget list", "budget_scenario_id", "budget_scenario_id", limit=5000),

    # Accounts Payable lookups and per-record details
    T("Payment terms", AP, APJ, "/paymentterms", "accountspayable/v1/paymentterms", key="id"),
    T("Buyers", AP, APJ, "/buyers", "accountspayable/v1/buyers", key="id"),
    T("Staff", AP, APJ, "/staff", "accountspayable/v1/staff", key="id"),
    T("FOBs", AP, APJ, "/fobs", "accountspayable/v1/fobs", key="id"),
    T("Products", AP, APJ, "/products", "accountspayable/v1/products", key="id"),
    T("Ship via", AP, APJ, "/shipvia", "accountspayable/v1/shipvia", key="id"),
    T("AP departments", AP, APJ, "/departments", "accountspayable/v1/departments", key="id"),
    T("Units of measure", AP, APJ, "/unitsofmeasure", "accountspayable/v1/unitsofmeasure", key="id"),
    T("Interfund sets", AP, APJ, "/interfundsets", "accountspayable/v1/interfundsets", key="id"),
    T("1099 states", AP, APJ, "/states1099", "accountspayable/v1/states1099", key="id"),
    T("Tax entities", AP, APJ, "/taxentities", "accountspayable/v1/taxentities", key="id"),
    T("Sales tax items", AP, APJ, "/salestaxitems", "accountspayable/v1/salestaxitems", key="id"),
    T("Activity types", AP, APJ, "/activitytypes", "accountspayable/v1/activitytypes", key="activity_type_id"),
    T("Organization addresses", AP, APJ, "/orgaddresses", "accountspayable/v1/orgaddresses", key="id"),
    F("Vendor addresses (by vendor ID)", AP, APJ, "/vendors/{vendor_id}/addresses", "accountspayable/v1/vendors/#{0}/addresses", "Vendor Id", "the vendor_id column of the Vendor table", "vendor_id"),
    F("Vendor contacts (by vendor ID)", AP, APJ, "/vendors/{vendor_id}/contacts", "accountspayable/v1/vendors/#{0}/contacts", "Vendor Id", "the vendor_id column of the Vendor table", "vendor_id"),
    F("Vendor notes (by vendor ID)", AP, APJ, "/vendors/{vendor_id}/notes", "accountspayable/v1/vendors/#{0}/notes", "Vendor Id", "the vendor_id column of the Vendor table", "vendor_id"),
    F("Vendor default distributions (by vendor ID)", AP, APJ, "/vendors/{vendor_id}/defaultdistributions", "accountspayable/v1/vendors/#{0}/defaultdistributions", "Vendor Id", "the vendor_id column of the Vendor table", "vendor_id", limit=500),
    F("Invoice adjustments (by invoice ID)", AP, APJ, "/invoices/{invoice_id}/adjustments", "accountspayable/v1/invoices/#{0}/adjustments", "Invoice Id", "the invoice_id column of the Invoice table", "invoice_id"),

    # Treasury extras
    L("Bank adjustment categories", TR, TRJ, "/bankaccounts/{bank_account_id}/adjustmentcategories", "treasury/v1/bankaccounts/#{0}/adjustmentcategories", "Bank account", "bank_account_id", "bank_account_id"),
    L("Credit cards", TR, TRJ, "/creditcardaccounts/{credit_card_account_id}/creditcards", "treasury/v1/creditcardaccounts/#{0}/creditcards", "Credit card accounts", "credit_card_account_id", "credit_card_account_id", limit=500, rename={"Inactive": "inactive"}),

    # Fixed Assets
    T("Asset", FA, FAJ, "/v1/assets", "fixedassets/v1/assets", key="asset_id", limit=500),
    T("Asset transaction", FA, FAJ, "/v1/transactions", "fixedassets/v1/transactions", limit=500),

    # Statistical Units
    T("Unit", SU, SUJ, "/v1/units", "statistical-unit/v1/units?include_inactive=true", key="unit_id", limit=5000, rename={"id": "unit_id", "integer": "is_integer"}),
    L("Unit counts", SU, SUJ, "/v1/units/{unit_id}/counts", "statistical-unit/v1/units/#{0}/counts", "Unit", "unit_id", "unit_id", limit=5000, rename={"id": "count_id"}),

    # Receivables (Accounts Receivable): pages of at most 50 rows, each list under its own field name
    T("Client", AR, ARJ, "/v1/clients", "receivables/v1/clients", key="id", list_field="clients"),
    T("AR invoice", AR, ARJ, "/v1/invoices", "receivables/v1/invoices", key="id", list_field="invoices"),
    T("Charge", AR, ARJ, "/v1/charges", "receivables/v1/charges", key="id", list_field="charges"),
    T("Payment", AR, ARJ, "/v1/payments", "receivables/v1/payments", key="id", list_field="payments"),
    T("Credit", AR, ARJ, "/v1/credits", "receivables/v1/credits", key="id", list_field="credits"),
    T("Refund", AR, ARJ, "/v1/refunds", "receivables/v1/refunds", key="id", list_field="refunds"),
    T("Return", AR, ARJ, "/v1/returns", "receivables/v1/returns", key="id", list_field="returns"),
    T("Billing item", AR, ARJ, "/v1/billingitems", "receivables/v1/billingitems", key="id", list_field="billing_items"),
    T("Recurring invoice", AR, ARJ, "/v1/recurringinvoices", "receivables/v1/recurringinvoices", key="id", list_field="recurring_invoices"),
    F("AR invoice line items (by invoice ID)", AR, ARJ, "/v1/invoices/{invoice_id}/lineitems", "receivables/v1/invoices/#{0}/lineitems", "Invoice Id", "the id column of the AR invoice table", "ar_invoice_id", list_field="line_items"),
]

M_KEYWORDS = {"and", "as", "each", "else", "error", "false", "if", "in", "is", "let", "meta", "not", "null", "or",
              "otherwise", "section", "shared", "then", "true", "try", "type"}
DATETIME_NAMES = {"date_added", "date_modified", "last_changed_date", "date_changed"}


def mname(field):
    if re.fullmatch(r"[A-Za-z_][A-Za-z0-9_]*", field) and field not in M_KEYWORDS:
        return field
    return '#"' + field + '"'


def ident(name):
    return "FE_" + re.sub(r"[^A-Za-z0-9]", "", name.title())


def mtext(s):
    return '"' + s.replace('"', '""') + '"'


def mlist(items):
    return "{" + ", ".join(mtext(i) for i in items) + "}"


class Ref:
    def __init__(self, folder):
        self.folder = Path(folder)
        self.cache = {}

    def doc(self, file):
        if file not in self.cache:
            self.cache[file] = json.loads((self.folder / file).read_text(encoding="utf-8"))
        return self.cache[file]

    def resolve(self, d, s):
        schemas = d["components"]["schemas"]
        while "$ref" in s:
            s = schemas[s["$ref"].split("/")[-1]]
        if "allOf" in s:
            props = {}
            for part in s["allOf"]:
                props.update(self.resolve(d, part).get("properties", {}))
            return {"type": "object", "properties": props}
        return s

    def item_fields(self, file, path, list_field):
        d = self.doc(file)
        content = d["paths"][path]["get"]["responses"]["200"]["content"]
        schema = self.resolve(d, next(iter(content.values()))["schema"])
        if schema.get("type") == "array":
            item = schema["items"]
        else:
            props = schema.get("properties", {})
            field = list_field or next(k for k in ("value", "results", "values") if k in props)
            item = self.resolve(d, props[field])["items"]
        item = self.resolve(d, item)
        fields = []
        for name, prop in item.get("properties", {}).items():
            prop = self.resolve(d, prop)
            t, f = prop.get("type"), prop.get("format")
            if t == "array":
                continue                                    # nested lists are left out
            if t == "object" or "properties" in prop:
                kind = "object"
            elif t == "integer":
                kind = "Int64.Type" if f == "int64" else "Int32.Type"
            elif t == "number":
                kind = "number"
            elif t == "boolean":
                kind = "logical"
            elif t == "string" and f in ("date-time", "date"):
                kind = "datetime" if name in DATETIME_NAMES else "date"
            else:
                kind = "text"
            fields.append((name, kind))
        if not fields:
            raise SystemExit(f"{file} {path}: no fields found")
        return fields


def generate(ref):
    types, rows, funcs = [], [], []
    by_name = {e["name"]: e for e in ENTRIES}
    for e in ENTRIES:
        fields = ref.item_fields(e["file"], e["path"], e.get("list_field"))
        tname = ident(e["name"]) + "Type"
        e["tname"] = tname
        body = ",\n".join(f"        {mname(n)} = nullable {('any' if k == 'object' else 'text' if k in ('date', 'datetime') else k)}" for n, k in fields)
        types.append(f"    // {e['name']}: GET {e['path']} ({e['file']})\n    {tname} = type table [\n{body}\n    ];\n")
        objects = [n for n, k in fields if k == "object"]
        dates = [e["rename"].get(n, n) for n, k in fields if k == "date"]
        datetimes = [e["rename"].get(n, n) for n, k in fields if k == "datetime"]
        renames = "{" + ", ".join("{" + mtext(a) + ", " + mtext(b) + "}" for a, b in e["rename"].items()) + "}"
        layout = f"FEGenericLayout(_, {mlist(objects)}, {renames}, {mlist(dates)}, {mlist(datetimes)}, {mtext(e.get('key')) if e.get('key') else 'null'})"
        if e["mode"] == "table":
            endpoint = mtext(e["route"] + ("#" + e["list_field"] if e["list_field"] else ""))
            rows.append(f"        {{{mtext(e['name'])}, {tname}, {endpoint}, {e['branch']}, each {layout}, {e['limit']}, false}}")
        elif e["mode"] == "loop":
            if e["parent"] in by_name:
                p = by_name[e["parent"]]
                proute, ptype, plimit = p["route"], p["tname"], p["limit"]
                pid = next((a for a, b in p["rename"].items() if b == e["parent_id"]), e["parent_id"])
            else:
                proute, ptype, plimit = EXISTING_PARENTS[e["parent"]]
                pid = e["parent_id"]
            loader = f"FELoadForEachParent(_, {mtext(pid)}, {mtext(e['carry_as'])}, {mtext(e['route'])}, {tname}, {e['limit']})"
            layout_l = layout.replace("FEGenericLayout(_,", f"FEGenericLayout({loader},", 1)
            rows.append(f"        {{{mtext(e['name'])}, {ptype}, {mtext(proute)}, {e['branch']}, each {layout_l}, {plimit}, false}}")
        else:
            fn = ident(e["name"]).replace("FE_", "FE")
            loader = f"FELoadForIds(ids, {mtext(e['carry_as'])}, {mtext(e['route'])}, {tname}, {e['limit']}, {mtext(e['list_field']) if e['list_field'] else 'null'})"
            layout_f = layout.replace("FEGenericLayout(_,", f"FEGenericLayout({loader},", 1)
            funcs.append(f"""    shared {fn}.Contents = Value.ReplaceType({fn}, {fn}Docs);

    {fn}Docs = type function (
        ids as (type text meta [
            Documentation.FieldCaption = {mtext(e['id_caption'])},
            Documentation.FieldDescription = {mtext('One or more IDs, comma-separated, from ' + e['id_source'] + '.')},
            Documentation.SampleValues = {{"1234", "1234, 1235"}}
        ]))
        as table meta [
            Documentation.Name = {mtext(e['name'])},
            Documentation.LongDescription = {mtext('One request per ID, so filter the parent table first and pass only the IDs you need.')}
        ];

    {fn} = (ids as any) as table => {layout_f};
""")
            rows.append(f"        {{{mtext(e['name'])}, {tname}, {fn}.Contents, {e['branch']}, null, {e['limit']}, false}}")
    return (BEGIN + "\n// Do not edit by hand: change ENTRIES in tools/generate_fe_tables.py and run it again.\n\n"
            + "\n".join(types) + "\n" + "\n".join(funcs) + "\n    FEGeneratedSchemaRows = {\n" + ",\n".join(rows) + "\n    };\n\n" + END)


def main():
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    p.add_argument("--reference", required=True, type=Path, help="folder holding the API reference .json files")
    p.add_argument("--pq", type=Path, default=PQ)
    a = p.parse_args()
    text = a.pq.read_text(encoding="utf-8")
    block = generate(Ref(a.reference))
    pattern = re.compile(re.escape(BEGIN) + r".*?" + re.escape(END), re.S)
    if not pattern.search(text):
        raise SystemExit(f"{a.pq}: marker lines not found")
    a.pq.write_text(pattern.sub(lambda m: block, text, count=1), encoding="utf-8")
    print(f"wrote {len(ENTRIES)} generated entries into {a.pq}")


if __name__ == "__main__":
    main()
