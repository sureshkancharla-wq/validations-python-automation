"""Standard SAP field facts (meaning, type, length, check table) used by profiling and rule generation."""

from __future__ import annotations

from typing import NamedTuple

from app.services.precheck_core import FIELD_ALIASES, norm


class SapField(NamedTuple):
    table: str
    label: str
    kind: str              # CHAR | CODE (upper-case key or customizing value) | FLAG (X or blank) | QUAN | DATE
    length: int = 0        # characters; 0 when not applicable
    check_table: str = ""


# "TABLE|FIELD|Label|KIND|length|check table"; lengths are S/4HANA (MATNR and BISMT had 18 in older ECC releases)
_DEFINITIONS = """
MARA|MATNR|Material number|CHAR|40|
MAKT|MAKTX|Material description|CHAR|40|
MARA|MTART|Material type|CODE|4|T134
MARA|MBRSH|Industry sector|CODE|1|T137
MARA|MATKL|Material group|CODE|9|T023
T023T|WGBEZ|Material group description|CHAR|20|
MARA|BISMT|Old material number|CHAR|40|
MARA|MEINS|Base unit of measure|CODE|3|T006
MARA|BSTME|Purchase order unit|CODE|3|T006
MARA|LABOR|Laboratory/design office|CODE|3|T024L
MARA|BRGEW|Gross weight|QUAN||
MARA|NTGEW|Net weight|QUAN||
MARA|GEWEI|Weight unit|CODE|3|T006
MARA|VOLUM|Volume|QUAN||
MARA|VOLEH|Volume unit|CODE|3|T006
MARA|TRAGR|Transportation group|CODE|4|TTGR
MARA|SPART|Division|CODE|2|TSPA
MARA|LAENG|Length|QUAN||
MARA|BREIT|Width|QUAN||
MARA|HOEHE|Height|QUAN||
MARA|MEABM|Unit of dimension|CODE|3|T006
MARA|PRDHA|Product hierarchy|CODE|18|T179
MARA|MSTAE|Cross-plant material status|CODE|2|T141
MARA|MSTAV|Cross-distribution-chain material status|CODE|2|TVMS
MARA|MSTDE|Cross-plant status valid from|DATE||
MARA|MSTDV|Cross-distribution-chain status valid from|DATE||
MARA|MFRPN|Manufacturer part number|CHAR|40|
MARA|MFRNR|Manufacturer|CHAR|10|
MARA|MTPOS_MARA|General item category group|CODE|4|TPTM
MARA|EXTWG|External material group|CODE|18|TWEW
MARA|EAN11|EAN/UPC|CHAR|18|
MARA|NUMTP|EAN category|CODE|2|TNTP
MARA|ERSDA|Created on|DATE||
MARA|LAEDA|Last changed on|DATE||
MARA|ERNAM|Created by|CHAR|12|
MARA|AENAM|Changed by|CHAR|12|
MARA|ZEINR|Document number|CHAR|22|
MARA|FERTH|Production/inspection memo|CHAR|18|
MARA|GROES|Size/dimensions|CHAR|32|
MARA|WRKST|Basic material|CHAR|48|
MARA|NORMT|Industry standard description|CHAR|18|
MARA|LVORM|Deletion flag|FLAG|1|
MARA|XCHPF|Batch management required|FLAG|1|
MARA|KZKFG|Configurable material|FLAG|1|
MARC|WERKS|Plant|CODE|4|T001W
MARC|EKGRP|Purchasing group|CODE|3|T024
MARC|DISMM|MRP type|CODE|2|T438A
MARC|DISPO|MRP controller|CODE|3|T024D
MARC|DISLS|Lot sizing procedure|CODE|2|T439A
MARC|BESKZ|Procurement type|CODE|1|
MARC|SOBSL|Special procurement type|CODE|2|T460A
MARC|MINBE|Reorder point|QUAN||
MARC|EISBE|Safety stock|QUAN||
MARC|BSTMI|Minimum lot size|QUAN||
MARC|BSTMA|Maximum lot size|QUAN||
MARC|BSTRF|Rounding value|QUAN||
MARC|MTVFP|Availability check group|CODE|2|TMVF
MARC|LADGR|Loading group|CODE|4|TLGR
MARC|MMSTA|Plant-specific material status|CODE|2|T141
MARC|PRCTR|Profit center|CODE|10|CEPC
MARD|LGORT|Storage location|CODE|4|T001L
MARM|MEINH|Alternative unit of measure|CODE|3|T006
MBEW|BKLAS|Valuation class|CODE|4|T025
MBEW|VPRSV|Price control (S or V)|CODE|1|
MBEW|STPRS|Standard price|QUAN||
MBEW|VERPR|Moving average price|QUAN||
MVKE|VKORG|Sales organization|CODE|4|TVKO
MVKE|VTWEG|Distribution channel|CODE|2|TVTW
MVKE|MTPOS|Item category group|CODE|4|TPTM
MVKE|KTGRM|Account assignment group|CODE|2|TVKM
KNA1|KUNNR|Customer number|CHAR|10|
LFA1|LIFNR|Vendor number|CHAR|10|
KNA1|KTOKD|Customer account group|CODE|4|T077D
LFA1|KTOKK|Vendor account group|CODE|4|T077K
KNA1|NAME1|Name|CHAR|35|
KNA1|NAME2|Name 2|CHAR|35|
KNA1|LAND1|Country key|CODE|3|T005
KNA1|ORT01|City|CHAR|35|
KNA1|PSTLZ|Postal code|CHAR|10|
KNA1|REGIO|Region|CODE|3|T005S
KNA1|STRAS|Street and house number|CHAR|35|
KNA1|SORTL|Sort field|CHAR|10|
KNA1|SPRAS|Language key|CODE|2|T002
KNA1|TELF1|Telephone 1|CHAR|16|
KNA1|TELFX|Fax number|CHAR|31|
KNA1|STCD1|Tax number 1|CHAR|16|
KNA1|STCD2|Tax number 2|CHAR|11|
KNA1|STCEG|VAT registration number|CHAR|20|
KNB1|BUKRS|Company code|CODE|4|T001
KNB1|AKONT|Reconciliation account|CHAR|10|SKB1
KNB1|ZTERM|Payment terms|CODE|4|T052
LFM1|EKORG|Purchasing organization|CODE|4|T024E
LFM1|WAERS|Currency|CODE|5|TCURC
LFBK|BANKS|Bank country key|CODE|3|T005
LFBK|BANKL|Bank key|CHAR|15|BNKA
LFBK|BANKN|Bank account number|CHAR|18|
ANLA|ANLN1|Main asset number|CHAR|12|
ANLA|ANLKL|Asset class|CODE|8|ANKA
CSKS|KOSTL|Cost center|CHAR|10|
CSKS|KOKRS|Controlling area|CODE|4|TKA01
SKA1|SAKNR|G/L account number|CHAR|10|
SKA1|KTOPL|Chart of accounts|CODE|4|T004
"""

FIELDS: dict[str, SapField] = {}
for _line in _DEFINITIONS.strip().splitlines():
    _table, _name, _label, _kind, _length, _check = _line.split("|")
    FIELDS[_name] = SapField(_table, _label, _kind, int(_length or 0), _check)

_BY_NAME = {norm(name): field for name, field in FIELDS.items()}
for _canonical, _aliases in FIELD_ALIASES.items():
    if _canonical in _BY_NAME:
        for _alias in _aliases:
            _BY_NAME.setdefault(_alias, _BY_NAME[_canonical])


def lookup(column: str) -> SapField | None:
    """The SAP field a column holds, also under a known alias such as MAKTX2."""
    return _BY_NAME.get(norm(column))
