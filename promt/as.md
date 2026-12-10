Build a production-ready Drawing Checker for Siemens NX 2306 using NX Open and VB.NET. The checker will be used by mechanical designers to audit drawings before release. It must run inside NX Drafting, support native and Teamcenter-managed drawings, and let the designer check the active sheet, selected sheets, or all sheets.

Run the audit in read-only mode. Preserve the drawing, model, associativity, and Teamcenter state. Use deterministic checks and show the evidence behind each finding.

1. DIMENSIONS AND TOLERANCES

Inspect linear, angular, diameter, radius, ordinate, basic, and reference dimensions. Capture the nominal value, displayed value, units, decimal precision, prefixes, suffixes, tolerance type, and associativity. Detect manual value overrides, broken associations, and violations of configured display rules.

Check bilateral, unilateral, limit, and fit tolerances. Calculate effective upper and lower limits where possible. Resolve the applicable tolerance from the dimension, a local note, or the drawing’s general tolerance using the configured precedence. Check quantity and unit conversions before comparing values. Apply the correct rules for basic and reference dimensions. Flag a missing dimension only when an approved checklist, reference drawing, or feature rule defines the requirement.

2. GD&T AND DATUMS

Check feature control frames against the selected standard and edition, such as the company’s adopted ASME Y14.5 edition. Evaluate geometric characteristics, tolerance values, zone symbols, modifiers, datum order, and multi-segment frames. Check related basic dimensions where the rule requires them and the drawing provides sufficient evidence.

Check datum feature symbols and datum targets for valid identifiers, attachments, target parameters, and unresolved references. Flag conflicting reuse of a datum identifier while allowing valid repeat references to the same datum. Route ambiguous feature associations or design intent to Engineering Review.

3. NOTES AND SPELLING

Check general notes, view notes, leader notes, and configured table text. Identify missing mandatory notes, spelling errors, unresolved attribute expressions, and broken leader attachments. Use a configurable engineering dictionary and protect approved abbreviations, material designations, part numbers, and standard references. Show the original text and suggested spelling.

4. TITLE BLOCK AND ATTRIBUTES

Validate drawing name, drawing number, part number where applicable, sheet number, total sheets where shown, weight or mass, referenced model identifier, and drawing scale. Define the authoritative source for each field in the rule profile and compare it with the displayed title block value. Handle linked fields and static text. Report blank values, unresolved links, stale displayed values, and source mismatches.

Validate configured attributes on the drawing, referenced part or assembly, and Teamcenter item or revision where applicable. Include the source property and revision in a mismatch finding. Compare mass using the referenced configuration, the configured units, and the required rounding. Check drawing scale independently of permitted view scale overrides.

5. VIEWS AND SHEET BOUNDARIES

Inspect base, projected, section, detail, auxiliary, and broken views where supported. Check view names, visible labels, view scale, referenced model, parent-view relationship, and update status. Use an NX-supported status to identify out-of-date views. Treat an unavailable status as Not Evaluated.

Check visible view geometry, dimensions, notes, symbols, and tables against the physical sheet boundary and configured drawing frame. Use sheet coordinates and account for sheet orientation, cropped views, and broken views. Distinguish objects outside the sheet from objects that are on the sheet but outside the drawing frame. Allow configured exceptions for border and title block geometry.

6. RULE ENGINE AND EVIDENCE

Store rule settings in a versioned configuration file. Include standard and edition, field mappings, tolerance precedence, naming patterns, spelling dictionaries, severity, and exceptions. Give each check a stable rule ID and one of these outcomes.

- Pass — The available evidence satisfies the rule.
- Fail — The available evidence confirms a rule violation.
- Warning — A configured advisory rule was triggered.
- Engineering Review — Drawing data is available, but the decision requires engineering judgment.
- Not Evaluated — Required data, a reference, or an NX API capability is unavailable.

For each finding, capture the rule ID, sheet, view, object identifier, actual value, expected value, source, reason, and suggested action. Track evaluated and unevaluated checks separately so the summary shows actual coverage. Continue the audit after individual object failures.

7. NX USER INTERFACE AND DELIVERABLES

Provide sheet and rule profile selection, Run and Cancel controls, progress by sheet, and a filterable results grid. Let the designer select a finding to activate its sheet and zoom to or temporarily highlight the object where supported. Export a detailed CSV and an HTML report.

Before implementing, create an API coverage matrix for NX 2306. For each check, identify the exact NX Open or UF API, the available evidence, and the behavior when that evidence is missing. Verify uncertain signatures against the NX 2306 assemblies, documentation, or a recorded journal. Keep data extraction, rule evaluation, and reporting independently testable. Deliver complete VB.NET source, any required UI resources, build and deployment instructions, a sample configuration, and sample reports.

8. ACCEPTANCE TESTS

Use copies of a clean multi-sheet drawing and a drawing with deliberately introduced defects. Demonstrate that the checker detects a broken dimension association, a GD&T or datum violation, a spelling error, a title block mismatch, an out-of-date view, and an object crossing the sheet boundary. Verify that it accepts a dimension covered by a general tolerance and a detail view with an allowed scale override. Confirm that an unavailable Teamcenter property is reported as Not Evaluated and that the audit leaves the drawing unchanged. State which tests were actually run in NX 2306.
