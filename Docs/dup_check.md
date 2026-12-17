# SAP S/4HANA Master Data Migration: Comprehensive Duplicate Validation Rules

Act as a Senior SAP S/4HANA Data Migration Consultant, SAP Master Data Governance Specialist, and Data Quality Analyst.

Create a comprehensive catalog of duplicate validation rules for SAP S/4HANA master data migration.

The objective is to identify:
- Exact duplicate records
- Duplicate business identifiers
- Potential business duplicates
- Conflicting master data
- Duplicate organizational assignments
- Fuzzy duplicates
- Duplicate legacy-to-SAP mappings

Focus exclusively on duplicate identification and associated business validation rules.

Do not provide implementation plans, Python code, SQL queries, system architecture, or development instructions.

## 1. Customer Master Duplicate Checks

| Rule ID | Fields to Compare | Check |
|---|---|---|
| CUS_D001 | Customer Number | Duplicate customer ID |
| CUS_D002 | Customer Name | Same customer name |
| CUS_D003 | Customer Name + Country | Same customer in one country |
| CUS_D004 | Customer Name + City | Potential duplicate customer |
| CUS_D005 | Customer Name + Postal Code | Similar customer records |
| CUS_D006 | Customer Name + Street + City | Duplicate address |
| CUS_D007 | Customer Name + Country + Postal Code | Potential duplicate location |
| CUS_D008 | Tax Number + Country + Tax Category | Repeated tax identity |
| CUS_D009 | VAT Registration Number + Country | Potential duplicate tax registration |
| CUS_D010 | Email Address | Shared contact email |
| CUS_D011 | Phone Number + Country | Shared contact number |
| CUS_D012 | Bank Country + Bank Key + Account Number | Shared bank account |
| CUS_D013 | Customer Number + Company Code | Duplicate company-code extension |
| CUS_D014 | Customer + Sales Organization + Distribution Channel + Division | Duplicate sales-area extension |
| CUS_D015 | Legacy Customer ID + Source System | Repeated source identifier |
| CUS_D016 | Customer Name Fuzzy Match + Address | Potentially identical customers |
| CUS_D017 | Customer Number + Conflicting Tax Number | Conflicting identity |
| CUS_D018 | Customer Number + Conflicting Name | Inconsistent customer data |

Treat shared emails, phone numbers, addresses, and bank accounts as review indicators rather than automatic duplicates.

## 2. Supplier/Vendor Master Duplicate Checks

| Rule ID | Fields to Compare | Check |
|---|---|---|
| SUP_D001 | Supplier Number | Duplicate supplier ID |
| SUP_D002 | Supplier Name | Repeated supplier name |
| SUP_D003 | Supplier Name + Country | Potential duplicate supplier |
| SUP_D004 | Supplier Name + City | Repeated supplier location |
| SUP_D005 | Supplier Name + Postal Code | Similar supplier records |
| SUP_D006 | Supplier Name + Street Address | Duplicate business address |
| SUP_D007 | Tax ID + Country + Tax Category | Repeated tax identity |
| SUP_D008 | VAT Number + Country | Potential duplicate VAT registration |
| SUP_D009 | Bank Country + Bank Key + Bank Account | Shared bank details |
| SUP_D010 | IBAN | Repeated international bank account |
| SUP_D011 | Supplier Email | Shared contact email |
| SUP_D012 | Supplier Phone + Country | Shared phone number |
| SUP_D013 | Supplier + Company Code | Duplicate financial extension |
| SUP_D014 | Supplier + Purchasing Organization | Duplicate purchasing extension |
| SUP_D015 | Legacy Supplier ID + Source System | Duplicate source identifier |
| SUP_D016 | Supplier Name Fuzzy Match + Country | Similar suppliers |
| SUP_D017 | Supplier ID + Conflicting Tax Details | Inconsistent tax information |
| SUP_D018 | Supplier ID + Conflicting Bank Details | Potential data inconsistency |

Pay particular attention to supplier identity, tax registration, and bank details.

Do not automatically classify shared bank accounts as duplicate suppliers.

## 3. Business Partner Master Duplicate Checks

| Rule ID | Fields to Compare | Check |
|---|---|---|
| BP_D001 | Business Partner Number | Duplicate BP identifier |
| BP_D002 | BP Name + Country | Potential duplicate organization |
| BP_D003 | BP Name + City + Postal Code | Similar business partner |
| BP_D004 | BP Name + Street Address | Same business location |
| BP_D005 | Tax Number + Country + Tax Category | Repeated tax identity |
| BP_D006 | VAT Number + Country | Duplicate registration candidate |
| BP_D007 | Identification Type + Identification Number + Issuing Country | Repeated identification |
| BP_D008 | Bank Country + Bank Key + Account Number | Shared bank account |
| BP_D009 | BP Email Address | Shared communications address |
| BP_D010 | BP Phone + Country | Shared contact number |
| BP_D011 | BP Number + BP Role | Duplicate role assignment |
| BP_D012 | BP Number + Address ID | Duplicate address assignment |
| BP_D013 | BP Number + Relationship Type + Related BP + Validity Period | Duplicate relationship |
| BP_D014 | Legacy Partner ID + Source System | Duplicate mapping |
| BP_D015 | Organization Name Fuzzy Match + Address | Potential identical organization |
| BP_D016 | BP Number + Conflicting Category | Conflicting BP classification |
| BP_D017 | BP Number + Conflicting Tax Identity | Identity inconsistency |

Distinguish between:
- Organizations
- Persons
- Groups
- Customers
- Suppliers
- Business partners holding multiple roles

Do not automatically mark customer and supplier roles belonging to the same business partner as duplicates.

## 4. Equipment Master Duplicate Checks

| Rule ID | Fields to Compare | Check |
|---|---|---|
| EQ_D001 | Equipment Number | Duplicate equipment ID |
| EQ_D002 | Material Number + Serial Number | Potential duplicate serialized equipment |
| EQ_D003 | Manufacturer + Manufacturer Serial Number | Repeated manufacturer identity |
| EQ_D004 | Manufacturer + Model + Serial Number | Potential repeated equipment |
| EQ_D005 | Equipment Description + Technical Object Type | Similar equipment |
| EQ_D006 | Equipment Description + Manufacturer | Potential duplicate equipment |
| EQ_D007 | Legacy Equipment ID + Source System | Duplicate legacy mapping |
| EQ_D008 | Equipment Number + Maintenance Plant | Repeated assignment |
| EQ_D009 | Equipment Number + Functional Location + Validity Period | Repeated installation record |
| EQ_D010 | Equipment Number + Conflicting Serial Number | Conflicting equipment identity |
| EQ_D011 | Manufacturer + Model + Fuzzy Description | Potential equipment duplicate |

Consider equipment history and validity periods before treating repeated installations as errors.

## 5. Functional Location Master Duplicate Checks

| Rule ID | Fields to Compare | Check |
|---|---|---|
| FL_D001 | Functional Location ID | Duplicate location identifier |
| FL_D002 | Functional Location Description + Maintenance Plant | Potential duplicate technical location |
| FL_D003 | Functional Location Description + Superior Functional Location | Similar hierarchy positions |
| FL_D004 | Functional Location ID + Structure Indicator | Repeated technical structure |
| FL_D005 | Functional Location ID + Maintenance Plant | Repeated assignment |
| FL_D006 | Functional Location ID + Conflicting Superior Location | Hierarchy inconsistency |
| FL_D007 | Legacy Functional Location ID + Source System | Duplicate legacy mapping |
| FL_D008 | Functional Location Description Fuzzy Match + Plant | Potential duplicate location |

Distinguish valid hierarchy relationships from duplicate technical locations.

## 6. Cost Center Master Duplicate Checks

| Rule ID | Fields to Compare | Check |
|---|---|---|
| CC_D001 | Controlling Area + Cost Center + Validity Period | Repeated validity record |
| CC_D002 | Cost Center Description + Controlling Area | Potential duplicate cost center |
| CC_D003 | Cost Center + Company Code + Overlapping Validity | Conflicting assignment candidate |
| CC_D004 | Cost Center + Profit Center + Validity Period | Repeated organizational assignment |
| CC_D005 | Cost Center + Controlling Area + Overlapping Validity Period | Potential validity conflict |
| CC_D006 | Legacy Cost Center ID + Source System | Duplicate mapping |
| CC_D007 | Cost Center + Conflicting Company Code for Same Effective Date | Data inconsistency |
| CC_D008 | Cost Center Description Fuzzy Match + Controlling Area | Potential business duplicate |

Allow valid historical time slices.

Flag overlapping validity periods without automatically treating every historical record as a duplicate.

## 7. Profit Center Master Duplicate Checks

| Rule ID | Fields to Compare | Check |
|---|---|---|
| PC_D001 | Controlling Area + Profit Center + Validity Period | Repeated validity record |
| PC_D002 | Profit Center Description + Controlling Area | Potential duplicate |
| PC_D003 | Profit Center + Overlapping Validity Period | Potential validity conflict within controlling area |
| PC_D004 | Profit Center + Responsible Person + Controlling Area | Similar assignments |
| PC_D005 | Profit Center + Segment + Validity Period | Repeated organizational combination |
| PC_D006 | Legacy Profit Center ID + Source System | Duplicate mapping |
| PC_D007 | Profit Center + Conflicting Segment on Same Effective Date | Data inconsistency |
| PC_D008 | Profit Center Description Fuzzy Match + Controlling Area | Potential business duplicate |

Consider organizational structures and valid time-dependent changes.

## 8. G/L Account Master Duplicate Checks

| Rule ID | Fields to Compare | Check |
|---|---|---|
| GL_D001 | Chart of Accounts + G/L Account | Duplicate account master |
| GL_D002 | G/L Account + Company Code | Duplicate company-code extension |
| GL_D003 | G/L Account Description + Chart of Accounts + Language | Potential duplicate account description |
| GL_D004 | G/L Account Description + Account Group | Similar account purpose |
| GL_D005 | G/L Account + Company Code + Conflicting Account Currency | Data inconsistency |
| GL_D006 | G/L Account + Conflicting Account Type within Chart of Accounts | Conflicting master attributes |
| GL_D007 | Legacy G/L Account + Source System | Duplicate source mapping |
| GL_D008 | Account Description Fuzzy Match + Chart of Accounts | Potential duplicate financial account |

Do not assume identical descriptions indicate duplicate financial accounts.

## 9. Asset Master Duplicate Checks

| Rule ID | Fields to Compare | Check |
|---|---|---|
| AST_D001 | Company Code + Asset Number + Subnumber | Duplicate asset identity |
| AST_D002 | Asset Description + Company Code | Potential duplicate asset |
| AST_D003 | Manufacturer + Serial Number | Repeated equipment identity |
| AST_D004 | Asset Description + Acquisition Date + Company Code | Similar asset |
| AST_D005 | Asset Number + Conflicting Asset Class | Data inconsistency |
| AST_D006 | Legacy Asset ID + Source System | Duplicate mapping |
| AST_D007 | Manufacturer + Serial Number + Company Code | Potential repeated physical asset |
| AST_D008 | Asset Description Fuzzy Match + Location | Potential duplicate asset |

Do not treat valid asset subnumbers as duplicates.

## 10. Work Center Master Duplicate Checks

| Rule ID | Fields to Compare | Check |
|---|---|---|
| WC_D001 | Work Center + Plant | Duplicate work center identity |
| WC_D002 | Work Center Description + Plant | Potential duplicate work center |
| WC_D003 | Work Center + Conflicting Category within Plant | Data inconsistency |
| WC_D004 | Work Center + Cost Center + Plant | Repeated assignment |
| WC_D005 | Work Center Description + Capacity Category + Plant | Similar operational resources |
| WC_D006 | Legacy Work Center ID + Source System | Duplicate mapping |

## 11. BOM Master Duplicate Checks

| Rule ID | Fields to Compare | Check |
|---|---|---|
| BOM_D001 | BOM Category + BOM Number + Alternative + Item Node | Repeated technical BOM item |
| BOM_D002 | Header Material + Plant + BOM Usage + Alternative BOM | Repeated material-BOM assignment candidate |
| BOM_D003 | Header Material + Plant + Alternative BOM + Item Number | Repeated item position |
| BOM_D004 | Header Material + Plant + Component + Item Category + Effective Period | Potential repeated component |
| BOM_D005 | Header Material + Plant + Component + Quantity + Unit | Exact combination repeated |
| BOM_D006 | BOM Assignment + Conflicting Component Quantity on Same Effective Date | Inconsistent version |
| BOM_D007 | Legacy BOM ID + Source System | Duplicate source mapping |

Respect:
- BOM alternatives
- BOM usage
- Change numbers
- Validity periods
- Item categories
- Intentionally repeated components

Treat component repetitions as review candidates unless the technical key and effective-date context demonstrate a duplicate.

## 12. Routing Master Duplicate Checks

| Rule ID | Fields to Compare | Check |
|---|---|---|
| RT_D001 | Task List Type + Group + Group Counter + Operation Identity + Validity | Repeated routing operation |
| RT_D002 | Material + Plant + Routing Group + Group Counter | Repeated routing allocation candidate |
| RT_D003 | Routing + Operation Number + Validity Period | Potential duplicate operation |
| RT_D004 | Routing + Work Center + Operation Number | Repeated assignment |
| RT_D005 | Routing + Conflicting Operation Details on Same Effective Date | Data inconsistency |
| RT_D006 | Legacy Routing ID + Source System | Duplicate mapping |

Account for alternative sequences, parallel sequences, change numbers, and valid routing versions.

## 13. Batch Master Duplicate Checks

| Rule ID | Fields to Compare | Check |
|---|---|---|
| BAT_D001 | Batch Number within Configured Batch Uniqueness Scope | Duplicate batch identity |
| BAT_D002 | Material + Batch Number | Potential duplicate material-batch record |
| BAT_D003 | Material + Plant + Batch Number | Potential duplicate plant-level batch record |
| BAT_D004 | Material + Batch + Conflicting Manufacturing Date | Data inconsistency |
| BAT_D005 | Material + Batch + Conflicting Expiration Date | Data inconsistency |
| BAT_D006 | Legacy Batch ID + Source System | Duplicate mapping |

Determine whether batch uniqueness is plant-level, material-level, or client-level before classifying records.

## 14. Classification Master Duplicate Checks

| Rule ID | Fields to Compare | Check |
|---|---|---|
| CLS_D001 | Class Type + Class Identifier | Duplicate class identity |
| CLS_D002 | Characteristic Identifier | Duplicate characteristic definition |
| CLS_D003 | Object + Class Type + Class + Assignment Context | Duplicate class assignment |
| CLS_D004 | Object + Characteristic + Value + Class Context | Repeated characteristic valuation |
| CLS_D005 | Class + Characteristic + Assignment Context | Repeated characteristic assignment |
| CLS_D006 | Characteristic Description + Data Type | Potential duplicate characteristic definition |
| CLS_D007 | Object + Characteristic + Conflicting Single-Value Assignment | Data inconsistency |
| CLS_D008 | Class Description Fuzzy Match + Class Type | Potential duplicate class |

Allow legitimate multivalue characteristics and context-dependent assignments.

## 15. Purchasing Info Record Duplicate Checks

| Rule ID | Fields to Compare | Check |
|---|---|---|
| PIR_D001 | Purchasing Info Record Number | Duplicate info record identity |
| PIR_D002 | Supplier + Material + Relevant Purchasing Context | Potential duplicate purchasing info record |
| PIR_D003 | Info Record + Purchasing Organization + Plant + Info Category | Repeated purchasing extension |
| PIR_D004 | Supplier + Material + Currency + Validity Period | Potential overlapping purchasing conditions |
| PIR_D005 | Info Record + Conflicting Order Unit in Same Context | Data inconsistency |
| PIR_D006 | Legacy Info Record ID + Source System | Duplicate mapping |

Consider purchasing organization, plant, info category, validity, and allowed multiple purchasing arrangements.

---

# Cross-Master Data Duplicate Checks

In addition to object-specific checks, evaluate the following cross-object scenarios.

| Rule ID | Comparison | Validation |
|---|---|---|
| CROSS_D001 | Customer vs Business Partner Tax Identity | Potential duplicate identity or mapping |
| CROSS_D002 | Supplier vs Business Partner Tax Identity | Potential duplicate identity or mapping |
| CROSS_D003 | Customer vs Supplier Name + Tax Identity | Same organization across roles |
| CROSS_D004 | Equipment vs Asset Manufacturer + Serial Number | Potential common physical asset |
| CROSS_D005 | Equipment vs Functional Location Assignment | Repeated assignment within the same effective period |
| CROSS_D006 | Material vs Equipment Material + Serial Number | Repeated serialized-object reference |
| CROSS_D007 | Cost Center vs Profit Center Organizational Assignment | Conflicting or repeated assignment |
| CROSS_D008 | Legacy ID + Source System + Target Object Type | Duplicate or conflicting migration mapping |
| CROSS_D009 | Source Record Mapped to Multiple Target IDs | Potential mapping inconsistency |
| CROSS_D010 | Multiple Independent Source Records Mapped to One Target ID | Possible intentional consolidation or mapping conflict |

Do not automatically flag valid customer/supplier roles on one Business Partner as unwanted duplicates.

Do not automatically reject intentional legacy-to-target consolidation.

---

# Common Duplicate Matching Categories

Classify each rule into one of these categories:

**1. EXACT_KEY_DUPLICATE**

Repeated records at the applicable SAP business-key level.

**2. COMPOSITE_KEY_DUPLICATE**

Repeated combinations of fields making up an organizational or technical key.

**3. POTENTIAL_BUSINESS_DUPLICATE**

Different identifiers potentially referring to the same business entity.

**4. FUZZY_DUPLICATE**

Similar records identified through differences in spelling, abbreviations, punctuation, spacing, or name ordering.

**5. CONFLICTING_DATA**

The same business key appearing with inconsistent attributes in the same applicable context.

**6. VALIDITY_OVERLAP**

Potentially conflicting records whose effective periods overlap.

**7. CROSS_OBJECT_DUPLICATE**

Possible duplicate identities or relationships across different master data objects.

**8. LEGACY_MAPPING_DUPLICATE**

Repeated or conflicting assignments between source-system records and target-system identifiers.

---

# Additional Duplicate Validation Requirements

For every master data object:

1. Distinguish technical duplicates from potential business duplicates.
2. Respect organizational levels, company codes, plants, and controlling areas.
3. Account for validity periods and historical versions.
4. Consider SAP Business Partner roles and relationships.
5. Preserve leading zeros in business identifiers.
6. Treat missing values separately from matching populated values.
7. Support exact and fuzzy business-attribute comparisons.
8. Distinguish legitimate repeated relationships from errors.
9. Identify inconsistent attributes associated with the same business key.
10. Include language, country, document category, or other relevant context where necessary.
11. Consider whether duplicates already exist in the target SAP system.
12. Clearly identify checks that require business confirmation.
13. Do not assume identical names, descriptions, addresses, or bank details always indicate duplicate master records.
14. Do not recommend automatically deleting, merging, or rejecting potential duplicates.

## Fuzzy Text Duplicate Guidance

For text-based business fields, compare normalized names and descriptions while retaining the original values for review.

- Ignore differences caused by case, punctuation, repeated spacing, and common separators.
- Review spelling variations, abbreviations, legal suffixes, and reordered name components.
- When country, city, postal code, or street fields are available, use the matching organizational or address context to reduce false positives.
- Classify fuzzy matches as `FUZZY_DUPLICATE` or `POTENTIAL_BUSINESS_DUPLICATE`, with `Review Required` unless a confirmed key or tax identity establishes the duplicate.
- Do not classify missing text values as duplicates of populated or other missing values.
- Preserve separate results for exact normalized matches and fuzzy matches so reviewers can distinguish confirmed conflicts from similarity candidates.

---

# Expected Output Format

Produce a consolidated SAP Master Data Duplicate Validation Catalog.

For every rule, provide:

- Master Data Object
- Rule ID
- Rule Name
- Fields Used
- SAP Technical Fields, where confidently established
- Matching Condition
- Duplicate Type
- Business Explanation
- Example Duplicate Scenario
- Example Valid Non-Duplicate Scenario
- Suggested Severity: Critical, High, Medium, or Low
- Recommended Classification: Error, Warning, or Review Required
- Relevant Organizational Context
- Relevant Validity Context
- Business Exceptions
- Whether the rule is a confirmed SAP key check or a proposed business-quality check

Use consistent terminology and maintain the same rule structure across all master data objects.

Identify any rule that needs confirmation against the specific SAP system's configuration.

Do not include implementation steps, coding instructions, technical architecture, development estimates, or project plans.

The final result should be a comprehensive, structured, business-focused duplicate validation rules catalog suitable for SAP S/4HANA data migration pre-check discussions.