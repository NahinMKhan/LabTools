FORMULA_FIELDS = ("scaled_h0k", "scaled_h298k", "scaled_zpe", "scaled_thermal")
CCSD_FORMULA_FIELDS = ("ccsd_h0k", "ccsd_h298k", "ccsd_dh0k", "ccsd_dh298k")
DH_FIELDS = ("dh0k", "dh298k")
# (DH column, the H column it subtracts): DFT (scaled H) and CCSD(T)
DFT_DH_PAIRS = (("dh0k", "scaled_h0k"), ("dh298k", "scaled_h298k"))
CCSD_DH_PAIRS = (("ccsd_dh0k", "ccsd_h0k"), ("ccsd_dh298k", "ccsd_h298k"))
HARTREE_TO_EV = "27.2116"   # written as text, exactly as in the lab's formulas


def relative_energy(col, row, ref, absolute_column=False):
    """(H of this row - H of the reactants) in eV. ref: one row (the reactants' "sum" row) or a tuple of reactant rows
    added up. The lab writes the DFT ones as "=(I13-$I$11)*27.2116" and the CCSD(T) ones as "=(T13-T$11)*27.2116"."""
    c = f"${col}" if absolute_column else col
    rows = (ref,) if isinstance(ref, int) else tuple(ref)
    base = "+".join(f"{c}${r}" for r in rows)
    if len(rows) > 1:
        base = f"({base})"
    return f"=({col}{row}-{base})*{HARTREE_TO_EV}"


def scaled_formulas(letters, row, scale_cell):
    """letters: field -> column letter for the columns present in the sheet.

    Only the ZPE part of each thermal correction is scaled, matching the lab's workbook:
    scaled H = H - ZPE + ZPE * factor.
    """
    ele, zpe, h0k, h298k = (letters.get(k) for k in ("ele", "zpe", "h0k", "h298k"))
    formulas = {}
    if "scaled_h0k" in letters and h0k and zpe:
        formulas["scaled_h0k"] = f"={h0k}{row}-{zpe}{row}+{zpe}{row}*{scale_cell}"
    if "scaled_h298k" in letters and h298k and zpe:
        formulas["scaled_h298k"] = f"={h298k}{row}-{zpe}{row}+{zpe}{row}*{scale_cell}"
    if "scaled_zpe" in letters and zpe:
        formulas["scaled_zpe"] = f"={zpe}{row}*{scale_cell}"
    if "scaled_thermal" in letters and "scaled_h298k" in letters and ele:
        formulas["scaled_thermal"] = f"={letters['scaled_h298k']}{row}-{ele}{row}"
    return formulas


def ccsd_formulas(letters, row, ref_row):
    """The lab's CCSD(T) columns: the DFT scaled ZPE / thermal correction added to the CCSD(T) energy, then the
    energy relative to the reactants in eV. ref_row: the reactants' "sum" row or a tuple of reactant rows; None -> no DH.

    CCSD H(0K) = CCSD ELE + scaled ZPE;  CCSD H(298K) = CCSD ELE + scaled thermal correction
    DH (0 K, eV) = (CCSD H(0K) - CCSD H(0K) of the reactants) * 27.2116, same for 298 K
    """
    ele = letters.get("ccsd_ele")
    formulas = {}
    for h, correction in (("ccsd_h0k", "scaled_zpe"), ("ccsd_h298k", "scaled_thermal")):
        if h in letters and ele and correction in letters:
            formulas[h] = f"={ele}{row}+{letters[correction]}{row}"
    for dh, h in CCSD_DH_PAIRS:
        if dh in letters and h in letters and ref_row:
            formulas[dh] = relative_energy(letters[h], row, ref_row)
    return formulas


def ap_formula(col, s2, singlet, triplet):
    """Approximate spin projection (Yamaguchi) of column col: the broken-symmetry singlet's value corrected with the
    triplet's, weighted by their <S**2> (column s2, before annihilation), exactly as the lab writes it:
    =((O256-0)/(O256-O255))*D255-((O255-0)/(O256-O255))*D256 for singlet row 255, triplet row 256."""
    st, ss = f"{s2}{triplet}", f"{s2}{singlet}"
    return f"=(({st}-0)/({st}-{ss}))*{col}{singlet}-(({ss}-0)/({st}-{ss}))*{col}{triplet}"


def dft_dh_formulas(letters, row, ref):
    """DH (0 K) / DH (298 K): the row's scaled H minus the reactants' (ref as in relative_energy), in eV."""
    return {dh: relative_energy(letters[h], row, ref, absolute_column=True)
            for dh, h in DFT_DH_PAIRS if dh in letters and h in letters and ref}
