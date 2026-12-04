# Commentary rules (agreed with the user, 04/12/2026)

## Format: one line, client by client
- A client with no manual journal: `<Client> ±X.Xm`
- A client whose movement is mainly a manual journal in this combo (the journal is ≥ 50% of its movement): `<Client> ±X.Xm due to <JE reason> journal`
- A client with a smaller journal: `<Client> ±X.Xm partly due to <JE reason> journal`
- Several journal reasons for one client: reasons joined with " / " and the word "journals"
- The remainder: `other clients ±X.Xm`

## How amounts are worked out
- **Client amount** = the client's EUR total for the current month minus its EUR total for the prior month, within the combo. FX is included in this amount, and it isn't split by repayment type.
- **FX translation** goes in its own column for the whole combo and is not added to the client amounts.
- **Units:** millions with one decimal place (`-30.0m`) when the combo movement is at least EUR 1m; otherwise thousands (`-609k`).

## Which clients are named
1. Sort the clients by the size of their movement (increases and decreases both count).
2. Name them in that order until **10 names** are reached or **90%** of the movement is explained, whichever comes first.
3. Skip clients whose amount rounds to zero.
4. **Other clients** is the balancing figure after rounding, so the amounts shown always add up to the combo movement.

## Names
- Legal endings are removed: "Halvorsen Shipping AS" becomes "Halvorsen Shipping".
- If two named clients end up with the same name, the client ID is added: "AuroraLogistics (K0041)".
- Portfolio rows show as "Portfolio level". Unallocated rows show as "Unallocated".

## Special cases
- Combo below the threshold: no comment.
- Combo above the threshold but **Unmatched** in the reconciliation: the comment reads "Check reconciliation – unmatched".

## Example
120100|LN-TL|RC10, movement −63.3m, FX translation +6.3m:
> Stellar Pharma -30.0m, BerkenPlastics -14.3m due to risk code reclass journal, Halvorsen Shipping -3.3m, NovaPharma -2.8m, Berken Transport -1.5m, KompasTransport -1.4m, Pyxis Hospitality -1.3m, KanaalChemicals +1.1m, PyxisRetail -1.0m, Noord-Logistics -0.9m, other clients -7.9m
