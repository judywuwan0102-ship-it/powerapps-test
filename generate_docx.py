import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn

def set_cell_background(cell, fill_hex):
    shading_xml = f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>'
    cell._tc.get_or_add_tcPr().append(parse_xml(shading_xml))

def set_cell_margins(cell, top=100, bottom=100, left=150, right=150):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement('w:tcMar')
    for m, val in [('top', top), ('bottom', bottom), ('left', left), ('right', right)]:
        node = OxmlElement(f'w:{m}')
        node.set(qn('w:w'), str(val))
        node.set(qn('w:type'), 'dxa')
        tcMar.append(node)
    tcPr.append(tcMar)

def add_code_block(doc, code_text):
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    
    cell = tbl.cell(0, 0)
    cell.width = Inches(6.5)
    set_cell_background(cell, "F3F4F6")
    set_cell_margins(cell, top=140, bottom=140, left=200, right=200)
    
    # Border
    tcPr = cell._tc.get_or_add_tcPr()
    tcBorders = parse_xml(f'<w:tcBorders {nsdecls("w")}><w:top w:val="single" w:sz="4" w:space="0" w:color="D1D5DB"/><w:left w:val="single" w:sz="24" w:space="0" w:color="004578"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="D1D5DB"/><w:right w:val="single" w:sz="4" w:space="0" w:color="D1D5DB"/></w:tcBorders>')
    tcPr.append(tcBorders)
    
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.line_spacing = 1.15
    run = p.add_run(code_text)
    run.font.name = 'Consolas'
    run.font.size = Pt(9.5)
    run.font.color.rgb = RGBColor(0x1F, 0x29, 0x37)
    
    # Add spacing after table
    p_after = doc.add_paragraph()
    p_after.paragraph_format.space_before = Pt(0)
    p_after.paragraph_format.space_after = Pt(6)

doc = docx.Document()

# Set page margins (0.75 in)
for section in doc.sections:
    section.top_margin = Inches(0.75)
    section.bottom_margin = Inches(0.75)
    section.left_margin = Inches(0.75)
    section.right_margin = Inches(0.75)

# Document Title
title_p = doc.add_paragraph()
title_p.paragraph_format.space_before = Pt(0)
title_p.paragraph_format.space_after = Pt(4)
run_title = title_p.add_run("Power Apps Canvas App Design & Power Fx Guide")
run_title.font.name = 'Segoe UI'
run_title.font.size = Pt(22)
run_title.font.bold = True
run_title.font.color.rgb = RGBColor(0x00, 0x45, 0x78)

sub_p = doc.add_paragraph()
sub_p.paragraph_format.space_before = Pt(0)
sub_p.paragraph_format.space_after = Pt(14)
run_sub = sub_p.add_run("CEI Follow-Up Actions Form — Container Layout Hierarchy, Control Properties & Patch() Formulas")
run_sub.font.name = 'Segoe UI'
run_sub.font.size = Pt(12)
run_sub.font.color.rgb = RGBColor(0x60, 0x5E, 0x5C)

# Target list info box
tbl_info = doc.add_table(rows=1, cols=1)
tbl_info.alignment = WD_TABLE_ALIGNMENT.CENTER
tbl_info.autofit = False
cell_info = tbl_info.cell(0, 0)
cell_info.width = Inches(6.5)
set_cell_background(cell_info, "EBF3FC")
set_cell_margins(cell_info, top=100, bottom=100, left=150, right=150)
p_info = cell_info.paragraphs[0]
p_info.paragraph_format.space_before = Pt(2)
p_info.paragraph_format.space_after = Pt(2)
r_info_bold = p_info.add_run("Target SharePoint List: ")
r_info_bold.font.bold = True
r_info_bold.font.name = 'Segoe UI'
r_info_bold.font.size = Pt(10)
r_info_bold.font.color.rgb = RGBColor(0x00, 0x45, 0x78)

r_info_text = p_info.add_run("'CEI Follow Up Actions'\nSite URL: https://clpgroup.sharepoint.com/sites/CleanEnergyImport\nList URL Path: /Lists/CEI%20follow%20up%20actions%20log/AllItems.aspx")
r_info_text.font.name = 'Segoe UI'
r_info_text.font.size = Pt(9.5)
r_info_text.font.color.rgb = RGBColor(0x32, 0x31, 0x30)

p_spacer = doc.add_paragraph()
p_spacer.paragraph_format.space_after = Pt(10)

# Section 1
h1 = doc.add_paragraph()
h1.paragraph_format.space_before = Pt(14)
h1.paragraph_format.space_after = Pt(6)
r_h1 = h1.add_run("1. Layout Hierarchy Using Containers (Horizontal & Vertical)")
r_h1.font.name = 'Segoe UI'
r_h1.font.size = Pt(15)
r_h1.font.bold = True
r_h1.font.color.rgb = RGBColor(0x00, 0x45, 0x78)

p_desc1 = doc.add_paragraph()
p_desc1.paragraph_format.space_after = Pt(6)
r_desc1 = p_desc1.add_run("To build this responsive, modern layout in Power Apps Canvas Studio, use nested Auto-Layout Containers (Vertical and Horizontal) with FlexibleWidth and FillPortions.")
r_desc1.font.name = 'Segoe UI'
r_desc1.font.size = Pt(10.5)

tree_text = """Screen: scrNewFollowUpActions
└── conMain (Vertical Container | Width: Parent.Width, Height: Parent.Height, VerticalOverflow: ScrollBar)
    │
    ├── conHeader (Horizontal Container | AlignItems: Center, JustifyContent: SpaceBetween)
    │   ├── conHeaderTitles (Vertical Container | FlexibleWidth: true)
    │   │   ├── lblHeaderTitle (Label: "New follow-up actions" | Bold, 20pt)
    │   │   └── lblHeaderSubtitle (Label: "Capture one meeting and up to four follow-up actions. Leave unused action cards blank." | 11pt, Gray)
    │   └── icoClose (Icon: Icon.Cancel / Icon.X)
    │
    ├── conMeetingSection (Horizontal Container | Gap: 16, PaddingBottom: 16)
    │   ├── conMeetingField (Vertical Container | FlexibleWidth: true, FillPortions: 1)
    │   │   ├── lblMeeting (Label: "Meeting")
    │   │   └── txtMeeting (TextInput)
    │   └── conMeetingDateField (Vertical Container | FlexibleWidth: true, FillPortions: 1)
    │       ├── lblMeetingDate (Label: "Meeting Date")
    │       └── dpMeetingDate (DatePicker or TextInput: "21 Aug 2026")
    │
    ├── conActionCardsContainer (Vertical Container | Gap: 16)
    │   │
    │   ├── conActionCard_1 (Vertical Container | Fill: White, Radius: 8, Border: 1px Gray, Padding: 16, Gap: 12)
    │   │   ├── conCardHeader_1 (Horizontal Container | JustifyContent: SpaceBetween, AlignItems: Center)
    │   │   │   ├── lblActionCardTitle_1 (Label: "Action 1" | Bold, 14pt)
    │   │   │   └── lblBadge_1 (Label: "Required" | Pill shape, Fill: #004578, Color: White)
    │   │   │
    │   │   ├── conActionTitle_1 (Vertical Container)
    │   │   │   ├── lblActionTitle_1 (Label: "Action title")
    │   │   │   └── txtActionTitle_1 (TextInput)
    │   │   │
    │   │   ├── conFollowUpAction_1 (Vertical Container)
    │   │   │   ├── lblFollowUpAction_1 (Label: "Follow up action")
    │   │   │   └── txtFollowUpAction_1 (TextInput | Mode: TextMode.MultiLine, Height: 80)
    │   │   │
    │   │   ├── conProgressDetail_1 (Vertical Container)
    │   │   │   ├── lblProgressDetail_1 (Label: "Progress detail")
    │   │   │   └── txtProgressDetail_1 (TextInput | Mode: TextMode.MultiLine, Height: 80)
    │   │   │
    │   │   ├── conProgressDateBanner_1 (Horizontal Container | Fill: #EBF3FC, Radius: 6, Padding: 8, AlignItems: Center, Gap: 8)
    │   │   │   ├── icoCalendar_1 (Icon: Icon.Calendar | Size: 16)
    │   │   │   └── lblProgressDate_1 (Label: Dynamic formatted date)
    │   │   │
    │   │   ├── conStatusAndCompletedRow_1 (Horizontal Container | Gap: 16)
    │   │   │   ├── conStatusCol_1 (Vertical Container | FlexibleWidth: true, FillPortions: 1)
    │   │   │   │   ├── lblStatus_1 (Label: "Status")
    │   │   │   │   └── ddStatus_1 (Dropdown | Items: ["In Progress", "Completed", "Pending", "Deferred"])
    │   │   │   └── conCompletedDateCol_1 (Vertical Container | FlexibleWidth: true, FillPortions: 1)
    │   │   │       ├── lblCompletedDate_1 (Label: "Action completed date")
    │   │   │       └── conCompletedStatusPill_1 (Horizontal Container | Border: 1px Gray, Radius: 4, Padding: 8, Gap: 8)
    │   │   │           ├── icoCheck_1 (Icon: Icon.Clock / Icon.CheckBadge)
    │   │   │           └── lblCompletedText_1 (Label: "Not completed yet")
    │   │   │
    │   │   └── conApproverAndStatusRow_1 (Horizontal Container | Gap: 16)
    │   │       ├── conApproverCol_1 (Vertical Container | FlexibleWidth: true, FillPortions: 1)
    │   │       │   ├── lblApprover_1 (Label: "Approver")
    │   │       │   └── cmbApprover_1 (ComboBox / People Picker | SelectMultiple: false)
    │   │       └── conApprovalStatusCol_1 (Vertical Container | FlexibleWidth: true, FillPortions: 1)
    │   │           ├── lblApprovalStatus_1 (Label: "Approval status")
    │   │           └── ddApprovalStatus_1 (Dropdown | Items: ["Pending Approval", "Approved", "Rejected"])
    │   │
    │   ├── conActionCard_2 (Vertical Container | Same structure as Action 1; Badge: "Optional", Fill: #F3F2F1, Color: #323130)
    │   ├── conActionCard_3 (Vertical Container | Same structure as Action 1; Badge: "Optional", Fill: #F3F2F1, Color: #323130)
    │   └── conActionCard_4 (Vertical Container | Same structure as Action 1; Badge: "Optional", Fill: #F3F2F1, Color: #323130)
    │
    └── conFooter (Horizontal Container | JustifyContent: End, AlignItems: Center, Gap: 12, PaddingTop: 16)
        ├── btnCancel (Button | Text: "Cancel", Fill: Transparent, BorderColor: #8A8886, Color: #323130)
        └── btnSaveActions (Button | Text: "Save actions", Fill: #004578, Color: White)"""

add_code_block(doc, tree_text)

# Section 2: Power Fx Formulas
h2 = doc.add_paragraph()
h2.paragraph_format.space_before = Pt(14)
h2.paragraph_format.space_after = Pt(6)
r_h2 = h2.add_run("2. Exact Power Fx Formulas")
r_h2.font.name = 'Segoe UI'
r_h2.font.size = Pt(15)
r_h2.font.bold = True
r_h2.font.color.rgb = RGBColor(0x00, 0x45, 0x78)

# Sub-section 2.1: HintText
h2_1 = doc.add_paragraph()
h2_1.paragraph_format.space_before = Pt(10)
h2_1.paragraph_format.space_after = Pt(4)
r_h2_1 = h2_1.add_run("A. HintText Properties for All Text Inputs")
r_h2_1.font.name = 'Segoe UI'
r_h2_1.font.size = Pt(12)
r_h2_1.font.bold = True
r_h2_1.font.color.rgb = RGBColor(0x00, 0x45, 0x78)

table_hint = doc.add_table(rows=1, cols=4)
table_hint.alignment = WD_TABLE_ALIGNMENT.CENTER
table_hint.autofit = False

headers = ["Control Name", "Field Label", "Property", "Exact Power Fx Formula / Value"]
col_widths = [Inches(1.5), Inches(1.2), Inches(1.0), Inches(2.8)]

hdr_cells = table_hint.rows[0].cells
for i, head_text in enumerate(headers):
    hdr_cells[i].width = col_widths[i]
    set_cell_background(hdr_cells[i], "004578")
    set_cell_margins(hdr_cells[i], top=100, bottom=100, left=100, right=100)
    p = hdr_cells[i].paragraphs[0]
    r = p.add_run(head_text)
    r.font.name = 'Segoe UI'
    r.font.size = Pt(9.5)
    r.font.bold = True
    r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

rows_data = [
    ("txtMeeting", "Meeting", "HintText", '"e.g. Weekly Operations Review"'),
    ("txtActionTitle_1 to 4", "Action title", "HintText", '"e.g. Send revised timeline"'),
    ("txtFollowUpAction_1 to 4", "Follow up action", "HintText", '"Describe the action, decision, or next step from the meeting"'),
    ("txtProgressDetail_1 to 4", "Progress detail", "HintText", '"Enter the latest progress update details for this action"'),
    ("cmbApprover_1 to 4", "Approver", "InputTextPlaceholder", '"Select approver"'),
    ("txtCompletedDate_1 to 4", "Action completed date", "HintText", '"Not completed yet"')
]

for idx, (c_name, f_lbl, prop, val) in enumerate(rows_data):
    row_cells = table_hint.add_row().cells
    bg_color = "F9FAFB" if idx % 2 == 1 else "FFFFFF"
    for j, val_cell in enumerate([c_name, f_lbl, prop, val]):
        row_cells[j].width = col_widths[j]
        set_cell_background(row_cells[j], bg_color)
        set_cell_margins(row_cells[j], top=80, bottom=80, left=100, right=100)
        p = row_cells[j].paragraphs[0]
        r = p.add_run(val_cell)
        r.font.name = 'Segoe UI' if j < 3 else 'Consolas'
        r.font.size = Pt(9)
        r.font.color.rgb = RGBColor(0x1F, 0x29, 0x37)

p_spacer2 = doc.add_paragraph()
p_spacer2.paragraph_format.space_after = Pt(8)

# Sub-section 2.2: Dynamic Date
h2_2 = doc.add_paragraph()
h2_2.paragraph_format.space_before = Pt(10)
h2_2.paragraph_format.space_after = Pt(4)
r_h2_2 = h2_2.add_run("B. Displaying 'Progress update date' Dynamically Formatted as '19 Aug 2026'")
r_h2_2.font.name = 'Segoe UI'
r_h2_2.font.size = Pt(12)
r_h2_2.font.bold = True
r_h2_2.font.color.rgb = RGBColor(0x00, 0x45, 0x78)

p_date_desc = doc.add_paragraph()
p_date_desc.paragraph_format.space_after = Pt(4)
r_dd = p_date_desc.add_run("Set the Text property of lblProgressDate_1 (and _2, _3, _4) inside the banner:")
r_dd.font.name = 'Segoe UI'
r_dd.font.size = Pt(10)

date_code = """// 1. Dynamic based on Today's Date:
"Progress update date: " & Text(Today(), "dd mmm yyyy")

// Note: Use "d mmm yyyy" if you prefer no leading zero on single-digit days (e.g. "9 Aug 2026")

// 2. Dynamic based on Meeting Date Picker (dpMeetingDate):
"Progress update date: " & Text(dpMeetingDate.SelectedDate, "dd mmm yyyy")

// 3. Static/Specific Date format:
"Progress update date: " & Text(Date(2026, 8, 19), "dd mmm yyyy")"""

add_code_block(doc, date_code)

# Sub-section 2.3: Patch Formula
h2_3 = doc.add_paragraph()
h2_3.paragraph_format.space_before = Pt(10)
h2_3.paragraph_format.space_after = Pt(4)
r_h2_3 = h2_3.add_run("C. Patch() Formula to Save Form to SharePoint List 'CEI Follow Up Actions'")
r_h2_3.font.name = 'Segoe UI'
r_h2_3.font.size = Pt(12)
r_h2_3.font.bold = True
r_h2_3.font.color.rgb = RGBColor(0x00, 0x45, 0x78)

p_patch_desc = doc.add_paragraph()
p_patch_desc.paragraph_format.space_after = Pt(4)
r_pd = p_patch_desc.add_run("Apply this formula to the OnSelect property of btnSaveActions. It saves Action 1 (Required) and conditionally saves Actions 2, 3, and 4 only if filled in.")
r_pd.font.name = 'Segoe UI'
r_pd.font.size = Pt(10)

patch_code_1 = """// 1. Validate required fields
If(
    IsBlank(txtMeeting.Text) || IsBlank(txtActionTitle_1.Text),
    Notify("Please enter the Meeting name and the required Action 1 title.", NotificationType.Error),

    // 2. Patch Action 1 (Required)
    Patch(
        'CEI Follow Up Actions',
        Defaults('CEI Follow Up Actions'),
        {
            Title: txtActionTitle_1.Text,
            Meeting: txtMeeting.Text,
            MeetingDate: dpMeetingDate.SelectedDate,
            ActionTitle: txtActionTitle_1.Text,
            FollowUpAction: txtFollowUpAction_1.Text,
            ProgressDetail: txtProgressDetail_1.Text,
            ProgressUpdateDate: Today(),
            Status: { Value: ddStatus_1.Selected.Value },
            Approver: If(
                !IsBlank(cmbApprover_1.Selected),
                {
                    Claims: "i:0#.f|membership|" & cmbApprover_1.Selected.Mail,
                    Department: "",
                    DisplayName: cmbApprover_1.Selected.DisplayName,
                    Email: cmbApprover_1.Selected.Mail,
                    JobTitle: "",
                    Picture: ""
                },
                Blank()
            ),
            ApprovalStatus: { Value: ddApprovalStatus_1.Selected.Value }
        }
    );

    // 3. Patch Action 2 (Optional - only if filled)
    If(
        !IsBlank(txtActionTitle_2.Text),
        Patch(
            'CEI Follow Up Actions',
            Defaults('CEI Follow Up Actions'),
            {
                Title: txtActionTitle_2.Text,
                Meeting: txtMeeting.Text,
                MeetingDate: dpMeetingDate.SelectedDate,
                ActionTitle: txtActionTitle_2.Text,
                FollowUpAction: txtFollowUpAction_2.Text,
                ProgressDetail: txtProgressDetail_2.Text,
                ProgressUpdateDate: Today(),
                Status: { Value: ddStatus_2.Selected.Value },
                Approver: If(
                    !IsBlank(cmbApprover_2.Selected),
                    {
                        Claims: "i:0#.f|membership|" & cmbApprover_2.Selected.Mail,
                        Department: "",
                        DisplayName: cmbApprover_2.Selected.DisplayName,
                        Email: cmbApprover_2.Selected.Mail,
                        JobTitle: "",
                        Picture: ""
                    },
                    Blank()
                ),
                ApprovalStatus: { Value: ddApprovalStatus_2.Selected.Value }
            }
        )
    );

    // 4. Patch Action 3 (Optional - only if filled)
    If(
        !IsBlank(txtActionTitle_3.Text),
        Patch(
            'CEI Follow Up Actions',
            Defaults('CEI Follow Up Actions'),
            {
                Title: txtActionTitle_3.Text,
                Meeting: txtMeeting.Text,
                MeetingDate: dpMeetingDate.SelectedDate,
                ActionTitle: txtActionTitle_3.Text,
                FollowUpAction: txtFollowUpAction_3.Text,
                ProgressDetail: txtProgressDetail_3.Text,
                ProgressUpdateDate: Today(),
                Status: { Value: ddStatus_3.Selected.Value },
                Approver: If(
                    !IsBlank(cmbApprover_3.Selected),
                    {
                        Claims: "i:0#.f|membership|" & cmbApprover_3.Selected.Mail,
                        Department: "",
                        DisplayName: cmbApprover_3.Selected.DisplayName,
                        Email: cmbApprover_3.Selected.Mail,
                        JobTitle: "",
                        Picture: ""
                    },
                    Blank()
                ),
                ApprovalStatus: { Value: ddApprovalStatus_3.Selected.Value }
            }
        )
    );

    // 5. Patch Action 4 (Optional - only if filled)
    If(
        !IsBlank(txtActionTitle_4.Text),
        Patch(
            'CEI Follow Up Actions',
            Defaults('CEI Follow Up Actions'),
            {
                Title: txtActionTitle_4.Text,
                Meeting: txtMeeting.Text,
                MeetingDate: dpMeetingDate.SelectedDate,
                ActionTitle: txtActionTitle_4.Text,
                FollowUpAction: txtFollowUpAction_4.Text,
                ProgressDetail: txtProgressDetail_4.Text,
                ProgressUpdateDate: Today(),
                Status: { Value: ddStatus_4.Selected.Value },
                Approver: If(
                    !IsBlank(cmbApprover_4.Selected),
                    {
                        Claims: "i:0#.f|membership|" & cmbApprover_4.Selected.Mail,
                        Department: "",
                        DisplayName: cmbApprover_4.Selected.DisplayName,
                        Email: cmbApprover_4.Selected.Mail,
                        JobTitle: "",
                        Picture: ""
                    },
                    Blank()
                ),
                ApprovalStatus: { Value: ddApprovalStatus_4.Selected.Value }
            }
        )
    );

    // 6. Notify and reset form
    Notify("Follow-up actions saved successfully!", NotificationType.Success);
    Reset(txtMeeting);
    Reset(txtActionTitle_1);
    Reset(txtFollowUpAction_1);
    Reset(txtProgressDetail_1);
    Reset(txtActionTitle_2);
    Reset(txtFollowUpAction_2);
    Reset(txtProgressDetail_2);
    Reset(txtActionTitle_3);
    Reset(txtFollowUpAction_3);
    Reset(txtProgressDetail_3);
    Reset(txtActionTitle_4);
    Reset(txtFollowUpAction_4);
    Reset(txtProgressDetail_4);
)"""

add_code_block(doc, patch_code_1)

# Alternative Pattern 2: Bulk Patch
h2_4 = doc.add_paragraph()
h2_4.paragraph_format.space_before = Pt(10)
h2_4.paragraph_format.space_after = Pt(4)
r_h2_4 = h2_4.add_run("Alternative Pattern: Bulk Patch using Collection & ForAll()")
r_h2_4.font.name = 'Segoe UI'
r_h2_4.font.size = Pt(12)
r_h2_4.font.bold = True
r_h2_4.font.color.rgb = RGBColor(0x00, 0x45, 0x78)

patch_code_2 = """// 1. Build local collection of all active actions
ClearCollect(
    colActiveActions,
    Filter(
        [
            {
                Title: txtActionTitle_1.Text,
                FollowUp: txtFollowUpAction_1.Text,
                Progress: txtProgressDetail_1.Text,
                Status: ddStatus_1.Selected.Value,
                Approver: cmbApprover_1.Selected,
                ApprovalStatus: ddApprovalStatus_1.Selected.Value
            },
            {
                Title: txtActionTitle_2.Text,
                FollowUp: txtFollowUpAction_2.Text,
                Progress: txtProgressDetail_2.Text,
                Status: ddStatus_2.Selected.Value,
                Approver: cmbApprover_2.Selected,
                ApprovalStatus: ddApprovalStatus_2.Selected.Value
            },
            {
                Title: txtActionTitle_3.Text,
                FollowUp: txtFollowUpAction_3.Text,
                Progress: txtProgressDetail_3.Text,
                Status: ddStatus_3.Selected.Value,
                Approver: cmbApprover_3.Selected,
                ApprovalStatus: ddApprovalStatus_3.Selected.Value
            },
            {
                Title: txtActionTitle_4.Text,
                FollowUp: txtFollowUpAction_4.Text,
                Progress: txtProgressDetail_4.Text,
                Status: ddStatus_4.Selected.Value,
                Approver: cmbApprover_4.Selected,
                ApprovalStatus: ddApprovalStatus_4.Selected.Value
            }
        ],
        !IsBlank(Title)
    )
);

// 2. Patch all active actions to SharePoint
ForAll(
    colActiveActions,
    Patch(
        'CEI Follow Up Actions',
        Defaults('CEI Follow Up Actions'),
        {
            Title: ThisRecord.Title,
            Meeting: txtMeeting.Text,
            MeetingDate: dpMeetingDate.SelectedDate,
            ActionTitle: ThisRecord.Title,
            FollowUpAction: ThisRecord.FollowUp,
            ProgressDetail: ThisRecord.Progress,
            ProgressUpdateDate: Today(),
            Status: { Value: ThisRecord.Status },
            Approver: If(
                !IsBlank(ThisRecord.Approver),
                {
                    Claims: "i:0#.f|membership|" & ThisRecord.Approver.Mail,
                    Department: "",
                    DisplayName: ThisRecord.Approver.DisplayName,
                    Email: ThisRecord.Approver.Mail,
                    JobTitle: "",
                    Picture: ""
                },
                Blank()
            ),
            ApprovalStatus: { Value: ThisRecord.ApprovalStatus }
        }
    )
);

Notify("All follow-up actions saved successfully!", NotificationType.Success);"""

add_code_block(doc, patch_code_2)

doc.save("/workspace/PowerApps_CEI_FollowUpActions_Guide.docx")
print("DOCX generated successfully at /workspace/PowerApps_CEI_FollowUpActions_Guide.docx")
