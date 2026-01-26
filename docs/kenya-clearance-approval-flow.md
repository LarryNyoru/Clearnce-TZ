# Kenya Clearance Request Approval Flow

## Overview

Kenya clearance requests go through a **two-stage approval process** tracked by `approval_stage`:

| Stage       | Description                                                                 |
| ----------- | --------------------------------------------------------------------------- |
| **Stage 0** | All approvers (except GDBS) must complete their approvals                   |
| **Stage 1** | Ready for GDBS approval (triggered when all stage 0 approvals are complete) |
| **Stage 2** | Complete                                                                    |

---

## Stage 0 - Parallel Approvals

All the following approvers can approve **in parallel**:

| #   | Approver                | Clearance Type         | Items Checked                                                                                                                             | Required For        |
| --- | ----------------------- | ---------------------- | ----------------------------------------------------------------------------------------------------------------------------------------- | ------------------- |
| 1   | **Line Manager**        | General                | Last date as per JML, Files and manuals, Training guides, Work tools and office keys, Safety equipment, Uniforms, Company assets returned | All requests        |
| 2   | **Staff Shop**          | Staff sales deductions | Staff sales deductions                                                                                                                    | KE & UG only        |
| 3   | **Tembo Sacco**         | Loan clearance         | Loan cleared                                                                                                                              | All requests        |
| 4   | **Facilities**          | Housing & Assets       | Housed/Not housed, Company keys returned, Fuel card returned                                                                              | All requests        |
| 5   | **Clinic**              | Medical                | Medical loan, Medical card returned and deactivated                                                                                       | KE, TZ, UG          |
| 6   | **T & E**               | Travel & Expenses      | Staff balance, T&E card/Procurement card deactivated                                                                                      | All requests        |
| 7   | **Finance**             | Financial              | P/Credit card returned, Advances, Deleted from Concur                                                                                     | All requests        |
| 8   | **Security**            | Access Control         | Card deactivated and returned                                                                                                             | All requests        |
| 9   | **HR Business Partner** | HR Exit                | Exit interview documented and signed, Share save option                                                                                   | All requests        |
| 10  | **Sales Operations**    | Sales Equipment        | DMS Phone returned, Distributor clearance certificate, Ink card returned, Company car and fuel card returned                              | **Sales dept only** |

> **Note:** Safety approval is NOT required for Kenya (only for Tanzania Supply department)

---

## Stage 1 - Final Approval (GDBS)

| #   | Approver | Clearance Type | Items Checked                                                                                                                                             |
| --- | -------- | -------------- | --------------------------------------------------------------------------------------------------------------------------------------------------------- |
| 11  | **GDBS** | IT & Systems   | JML Reference number, SAP reference number, Software cleared, Hardware cleared, Laptop returned, Mobile phone returned, Deactivate voice and data bundles |

---

## Approval Transition Logic

The system automatically transitions from Stage 0 to Stage 1 when `dbsReady()` returns `true`.

### Conditions for GDBS Readiness (Kenya)

All of the following must be approved:

```
Default Approvers (Required for all):
- Line Manager (lm_date)
- Sacco (sacco_app_date)
- Facilities (facilities_app_date)
- T & E (te_app_date)
- Finance (finance_app_date)
- Security (security_app_date)
- HR Business Partner (hr_bp_date)

Kenya-Specific Approvers:
- Staff Shop (staff_shop_date)
- Clinic (clinic_app_date)

Conditional Approvers:
- Sales Operations (sales_app_date) - Only if department = "Sales"
```

---

## Kenya-Specific Configuration

| Property                      | Value                                                                                      |
| ----------------------------- | ------------------------------------------------------------------------------------------ |
| Country Code                  | `KE`                                                                                       |
| Non-default Approver Controls | `#shopApprover`, `#clinicApprover`                                                         |
| Business Units                | EABL Group, KBL, UDV, Diageo Enterprise Operations, Diageo Business Services, EAML, Kisumu |
| Has Sales Approval            | Yes (for Sales department)                                                                 |
| Has Safety Approval           | No                                                                                         |
| Sacco Name                    | Tembo Sacco                                                                                |

---

## Data Storage

### Main Request List (`clearance_requests`)

Stores core approver assignments and approval dates:

| Field                                        | Description                     |
| -------------------------------------------- | ------------------------------- |
| `line_managerId`                             | Line Manager approver ID        |
| `lm_date`, `lm_rmks`                         | Approval date and remarks       |
| `staff_shop_appId`                           | Staff Shop approver ID          |
| `staff_shop_date`, `staff_shop_rmks`         | Approval date and remarks       |
| `sacco_appId`                                | Sacco approver ID               |
| `sacco_app_date`, `sacco_app_rmks`           | Approval date and remarks       |
| `facilities_appId`                           | Facilities approver ID          |
| `facilities_app_date`, `facilities_app_rmks` | Approval date and remarks       |
| `clinic_appId`                               | Clinic approver ID              |
| `clinic_app_date`, `clinic_app_rmks`         | Approval date and remarks       |
| `te_appId`                                   | T&E approver ID                 |
| `te_app_date`, `te_app_rmks`                 | Approval date and remarks       |
| `finance_appId`                              | Finance approver ID             |
| `finance_app_date`, `finance_app_rmks`       | Approval date and remarks       |
| `security_appId`                             | Security approver ID            |
| `security_app_date`, `security_app_rmks`     | Approval date and remarks       |
| `hr_bpId`                                    | HR Business Partner approver ID |
| `hr_bp_date`, `hr_bp_rmks`                   | Approval date and remarks       |
| `approval_stage`                             | Current stage (0, 1, or 2)      |

### Extended Request List (`clearance_requests_ext`)

Stores additional approver assignments:

| Field          | Description                  |
| -------------- | ---------------------------- |
| `request_id`   | Reference to main request    |
| `dbs_appId`    | GDBS approver ID             |
| `sales_appId`  | Sales Operations approver ID |
| `safety_appId` | Safety approver ID           |

---

## Visual Flow Diagram

```
                    +------------------+
                    | Request Created  |
                    | (approval_stage=0)|
                    +--------+---------+
                             |
         +-------------------+-------------------+
         |                   |                   |
         v                   v                   v
  +-----------+      +-----------+       +-----------+
  |Line Manager|     |Staff Shop |       |Tembo Sacco|
  +-----------+      +-----------+       +-----------+
         |                   |                   |
         v                   v                   v
  +-----------+      +-----------+       +-----------+
  |Facilities |      |  Clinic   |       |   T & E   |
  +-----------+      +-----------+       +-----------+
         |                   |                   |
         v                   v                   v
  +-----------+      +-----------+       +-----------+
  |  Finance  |      | Security  |       |  HR BP    |
  +-----------+      +-----------+       +-----------+
         |                   |                   |
         |    (If Sales Dept)|                   |
         |           v       |                   |
         |    +-----------+  |                   |
         |    |Sales Ops  |  |                   |
         |    +-----------+  |                   |
         |           |       |                   |
         +-------------------+-------------------+
                             |
                             v
                    +------------------+
                    | All Stage 0 Done |
                    | (approval_stage=1)|
                    +--------+---------+
                             |
                             v
                    +------------------+
                    |      GDBS        |
                    +--------+---------+
                             |
                             v
                    +------------------+
                    |    Complete      |
                    | (approval_stage=2)|
                    +------------------+
```

---

## Request Status

| approval_stage | Status Display              |
| -------------- | --------------------------- |
| 0              | In Progress                 |
| 1              | In Progress (Awaiting GDBS) |
| 2              | Complete                    |

---

## Source Files

| File                                             | Purpose                               |
| ------------------------------------------------ | ------------------------------------- |
| `form templates/clearance-form-ke-template.html` | Kenya clearance form PDF template     |
| `SiteAssets/new-assets/js/global.js`             | Country configuration, approval logic |
| `SiteAssets/new-assets/js/clearance-request.js`  | Request submission                    |
| `SiteAssets/new-assets/js/clearance-approval.js` | Approval submission                   |
| `SiteAssets/new-assets/js/api.service.js`        | SharePoint API service                |
