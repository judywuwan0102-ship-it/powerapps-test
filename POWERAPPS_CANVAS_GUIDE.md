# Power Apps Canvas App Design & Power Fx Guide: CEI Follow-Up Actions Form

This guide outlines the layout container hierarchy, control properties, dynamic date formatting, and `Patch()` formulas for the **New follow-up actions** form based on the design specification.

---

## 1. Container Layout Hierarchy (Horizontal & Vertical)

To build this responsive, modern layout in Power Apps Canvas Studio, use nested **Auto-Layout Containers** (Vertical and Horizontal).

### Visual Tree Structure

```text
Screen: scrNewFollowUpActions
└── conMain (Vertical Container)
    ├── conHeader (Horizontal Container)
    │   ├── conHeaderTitles (Vertical Container)
    │   │   ├── lblHeaderTitle (Text: "New follow-up actions")
    │   │   └── lblHeaderSubtitle (Text: "Capture one meeting and up to four follow-up actions. Leave unused action cards blank.")
    │   └── icoClose (Icon: Icon.Cancel / Icon.X)
    │
    ├── conMeetingSection (Horizontal Container - 2 Columns)
    │   ├── conMeetingNameCol (Vertical Container - FlexibleWidth: true, Fill: 1)
    │   │   ├── lblMeeting (Text: "Meeting")
    │   │   └── txtMeeting (TextInput)
    │   └── conMeetingDateCol (Vertical Container - FlexibleWidth: true, Fill: 1)
    │       ├── lblMeetingDate (Text: "Meeting Date")
    │       └── dpMeetingDate (DatePicker or DateTextInput)
    │
    ├── conActionCardsContainer (Vertical Container - Scrollable / Dynamic)
    │   │
    │   ├── conActionCard_1 (Vertical Container - Card styling with Border & Radius)
    │   │   ├── conCardHeader_1 (Horizontal Container)
    │   │   │   ├── lblActionTitleHeader_1 (Text: "Action 1", Bold)
    │   │   │   └── lblRequiredBadge_1 (Label / Badge: "Required", Blue Fill, White Text)
    │   │   ├── conActionTitle_1 (Vertical Container)
    │   │   │   ├── lblActionTitle_1 (Text: "Action title")
    │   │   │   └── txtActionTitle_1 (TextInput)
    │   │   ├── conFollowUpAction_1 (Vertical Container)
    │   │   │   ├── lblFollowUpAction_1 (Text: "Follow up action")
    │   │   │   └── txtFollowUpAction_1 (TextInput, Mode: Multiline)
    │   │   ├── conProgressDetail_1 (Vertical Container)
    │   │   │   ├── lblProgressDetail_1 (Text: "Progress detail")
    │   │   │   └── txtProgressDetail_1 (TextInput, Mode: Multiline)
    │   │   ├── conProgressDateBanner_1 (Horizontal Container - Pill/Banner Fill: Light Gray/Blue)
    │   │   │   ├── icoCalendar_1 (Icon: Icon.Calendar)
    │   │   │   └── lblProgressDate_1 (Label: Dynamic formatted date)
    │   │   ├── conStatusCompletedRow_1 (Horizontal Container - 2 Columns)
    │   │   │   ├── conStatusCol_1 (Vertical Container - FlexibleWidth: true, Fill: 1)
    │   │   │   │   ├── lblStatus_1 (Text: "Status")
    │   │   │   │   └── ddStatus_1 (Dropdown: ["In Progress", "Completed", "Pending", "Deferred"])
    │   │   │   └── conCompletedDateCol_1 (Vertical Container - FlexibleWidth: true, Fill: 1)
    │   │   │       ├── lblCompletedDate_1 (Text: "Action completed date")
    │   │   │       └── conCompletedStatusPill_1 (Horizontal Container / DatePicker)
    │   │   │           ├── icoCheckCircle_1 (Icon: Icon.CheckBadge / Clock)
    │   │   │           └── lblCompletedStatusText_1 (Text: "Not completed yet")
    │   │   └── conApproverRow_1 (Horizontal Container - 2 Columns)
    │   │       ├── conApproverCol_1 (Vertical Container - FlexibleWidth: true, Fill: 1)
    │   │       │   ├── lblApprover_1 (Text: "Approver")
    │   │       │   └── cmbApprover_1 (ComboBox: Office365Users / SharePoint Person Picker)
    │   │       └── conApprovalStatusCol_1 (Vertical Container - FlexibleWidth: true, Fill: 1)
    │   │           ├── lblApprovalStatus_1 (Text: "Approval status")
    │   │           └── ddApprovalStatus_1 (Dropdown: ["Pending Approval", "Approved", "Rejected"])
    │   │
    │   ├── conActionCard_2 (Vertical Container - Same structure; Badge: "Optional" - Gray Fill)
    │   ├── conActionCard_3 (Vertical Container - Same structure; Badge: "Optional" - Gray Fill)
    │   └── conActionCard_4 (Vertical Container - Same structure; Badge: "Optional" - Gray Fill)
    │
    └── conFooter (Horizontal Container - Bottom Bar / Right Aligned)
        ├── btnCancel (Button: "Cancel" - Secondary outline/light fill)
        └── btnSaveActions (Button: "Save actions" - Primary dark blue fill)
```

---

## 2. Power Fx Formulas

### A. HintText Properties for All Text Inputs

| Control Name | Field Label | Property | Power Fx Value |
| :--- | :--- | :--- | :--- |
| `txtMeeting` | Meeting | `HintText` | `"e.g. Weekly Operations Review"` |
| `txtActionTitle_1` to `txtActionTitle_4` | Action title | `HintText` | `"e.g. Send revised timeline"` |
| `txtFollowUpAction_1` to `txtFollowUpAction_4` | Follow up action | `HintText` | `"Describe the action, decision, or next step from the meeting"` |
| `txtProgressDetail_1` to `txtProgressDetail_4` | Progress detail | `HintText` | `"Enter the latest progress update details for this action"` |
| `cmbApprover_1` to `cmbApprover_4` | Approver | `InputTextPlaceholder` | `"Select approver"` |
| `txtCompletedDate_1` to `txtCompletedDate_4` | Action completed date (if input) | `HintText` | `"Not completed yet"` |

---

### B. Displaying 'Progress update date' Dynamically Formatted as '19 Aug 2026'

Set the `Text` property of the `lblProgressDate` control inside the banner:

#### 1. Formatted to Today's Dynamic Date:
```powerfx
"Progress update date: " & Text(Today(), "dd mmm yyyy")
```
*(For single-digit dates without leading zeros, e.g. `9 Aug 2026` vs `09 Aug 2026`, use `"d mmm yyyy"`)*

#### 2. Formatted from the Meeting Date Picker (`dpMeetingDate`):
```powerfx
"Progress update date: " & Text(dpMeetingDate.SelectedDate, "dd mmm yyyy")
```

#### 3. Explicit Target Date (19 Aug 2026) Representation:
```powerfx
"Progress update date: " & Text(Date(2026, 8, 19), "dd mmm yyyy")
```

---

### C. `Patch()` Formula to Save Form to SharePoint List 'CEI Follow Up Actions'

**Target SharePoint List Details:**
- **Site URL:** `https://clpgroup.sharepoint.com/sites/CleanEnergyImport`
- **List Name:** `'CEI Follow Up Actions'` (URL: `CEI follow up actions log`)

---

#### Pattern 1: Normalized List (One Row per Action Item - Best Practice)
Since Action 1 is **Required** and Actions 2–4 are **Optional**, we patch Action 1 directly and conditionally patch Actions 2, 3, and 4 only if their `Action title` is not blank.

Apply this formula to the `OnSelect` property of `btnSaveActions`:

```powerfx
// 1. Validation Check for Required Fields
If(
    IsBlank(txtMeeting.Text) || IsBlank(txtActionTitle_1.Text),
    Notify("Please fill in the Meeting and Required Action 1 details.", NotificationType.Error),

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

    // 6. User Feedback & Navigation/Reset
    Notify("Follow-up actions saved successfully!", NotificationType.Success);
    Reset(txtMeeting);
    Reset(dpMeetingDate);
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
)
```

---

#### Pattern 2: Bulk Patch using Collection & `ForAll`
If you want a cleaner, modular formula:

```powerfx
// 1. Build a local collection of all active actions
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

// 2. Patch all active actions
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

Notify("All follow-up actions saved successfully!", NotificationType.Success);
```

---

#### Pattern 3: Single Item with Flattened Fields (1 Row per Meeting)
If your SharePoint list stores all 4 actions as columns in a single list row:

```powerfx
Patch(
    'CEI Follow Up Actions',
    Defaults('CEI Follow Up Actions'),
    {
        Title: txtMeeting.Text,
        MeetingDate: dpMeetingDate.SelectedDate,

        // Action 1
        Action1_Title: txtActionTitle_1.Text,
        Action1_FollowUpAction: txtFollowUpAction_1.Text,
        Action1_ProgressDetail: txtProgressDetail_1.Text,
        Action1_ProgressDate: Today(),
        Action1_Status: { Value: ddStatus_1.Selected.Value },
        Action1_Approver: cmbApprover_1.Selected,
        Action1_ApprovalStatus: { Value: ddApprovalStatus_1.Selected.Value },

        // Action 2
        Action2_Title: txtActionTitle_2.Text,
        Action2_FollowUpAction: txtFollowUpAction_2.Text,
        Action2_ProgressDetail: txtProgressDetail_2.Text,
        Action2_ProgressDate: If(!IsBlank(txtActionTitle_2.Text), Today(), Blank()),
        Action2_Status: { Value: ddStatus_2.Selected.Value },
        Action2_Approver: cmbApprover_2.Selected,
        Action2_ApprovalStatus: { Value: ddApprovalStatus_2.Selected.Value },

        // Action 3
        Action3_Title: txtActionTitle_3.Text,
        Action3_FollowUpAction: txtFollowUpAction_3.Text,
        Action3_ProgressDetail: txtProgressDetail_3.Text,
        Action3_ProgressDate: If(!IsBlank(txtActionTitle_3.Text), Today(), Blank()),
        Action3_Status: { Value: ddStatus_3.Selected.Value },
        Action3_Approver: cmbApprover_3.Selected,
        Action3_ApprovalStatus: { Value: ddApprovalStatus_3.Selected.Value },

        // Action 4
        Action4_Title: txtActionTitle_4.Text,
        Action4_FollowUpAction: txtFollowUpAction_4.Text,
        Action4_ProgressDetail: txtProgressDetail_4.Text,
        Action4_ProgressDate: If(!IsBlank(txtActionTitle_4.Text), Today(), Blank()),
        Action4_Status: { Value: ddStatus_4.Selected.Value },
        Action4_Approver: cmbApprover_4.Selected,
        Action4_ApprovalStatus: { Value: ddApprovalStatus_4.Selected.Value }
    }
);
Notify("Meeting and follow-up actions recorded!", NotificationType.Success);
```
