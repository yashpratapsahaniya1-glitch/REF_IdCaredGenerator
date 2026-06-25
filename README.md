# REF_IdCaredGenerator

## Description

A UiPath RPA automation project built on the **Robotic Enterprise Framework (REFramework)** that generates employee ID cards at scale using a **Dispatcher–Performer** architecture. The **Dispatcher** reads employee data from an Excel spreadsheet, validates each record, generates an error report, sends a summary email, and uploads valid records as queue items to UiPath Orchestrator. The **Performer** (REFramework State Machine) picks each queue item, populates a Word template with the employee's details and photo, exports the ID card as both `.docx` and `.pdf`, emails the generated card, and updates the transaction status — all with built-in retry logic, exception handling, and comprehensive logging.

---

## Architecture & Framework

This project is built using the **UiPath Robotic Enterprise Framework (REFramework)**.

- Built on top of the *Transactional Business Process* template
- Uses a **State Machine** layout for the phases of the automation project
- Implements a **Dispatcher–Performer** pattern via Orchestrator Queues
- Offers high-level logging, exception handling, and recovery
- Keeps external settings in `Config.xlsx` and Orchestrator assets
- Retrieves email credentials securely from Orchestrator Credential assets
- Takes screenshots in case of system exceptions

---

## High-Level Architecture

```mermaid
flowchart LR
    subgraph Dispatcher ["Dispatcher (Dispatcher.xaml)"]
        A["📂 Read Excel\n(Data.xlsx)"] --> B["✅ Validate\nRecords"]
        B --> C["📊 Generate\nError Report"]
        C --> D["📧 Email Summary\nReport"]
        D --> E["📤 Bulk Add to\nOrchestrator Queue"]
    end

    subgraph Orchestrator ["UiPath Orchestrator"]
        F[("🗄️ Queue\n(Transaction Items)")]
    end

    subgraph Performer ["Performer (Main.xaml — REFramework)"]
        G["📥 Get Transaction\nItem from Queue"] --> H["🔍 Validate\nQueue Item Data"]
        H --> I["📝 Replace Placeholders\nin Word Template"]
        I --> J["💾 Save .docx\n& Export .pdf"]
        J --> K["📧 Email ID Card\n(PDF)"]
        K --> L["✔️ Set Transaction\nStatus"]
    end

    E --> F
    F --> G
```

---

## Detailed Process Flow

### Dispatcher Flow

```mermaid
flowchart TD
    Start([Start Dispatcher]) --> Init["Load Config\n(Config.xlsx)"]
    Init --> FolderCheck{"Required Folders\n& Files Exist?"}

    FolderCheck -- "No" --> CreateFolders["Create Missing\nFolders & Files"]
    CreateFolders --> ReadExcel
    FolderCheck -- "Yes" --> ReadExcel["Read Excel\n(Data\\Input\\Data.xlsx)\nSheet: CardData"]

    ReadExcel --> ForEach["For Each Row\nin DataTable"]

    ForEach --> ValidateDOJ{"DOJ\nEmpty?"}
    ValidateDOJ -- "Yes" --> MarkRemove["Status = Remove\nReason: DOJ Empty"]
    ValidateDOJ -- "No" --> ValidateEmp{"EmpCode\nEmpty?"}
    ValidateEmp -- "Yes" --> MarkRemove2["Status = Remove\nReason: EmpCode Empty"]
    ValidateEmp -- "No" --> MarkOk["Status = Ok"]

    MarkRemove --> AddRow["Add Row to\nFiltered DataTable"]
    MarkRemove2 --> AddRow
    MarkOk --> AddRow
    AddRow --> ForEach

    ForEach -- "Done" --> FilterAll["Filter & Write:\nAll Data → Sheet1"]
    FilterAll --> FilterEmpty["Filter & Write:\nEmpty/Error Data → Sheet2"]
    FilterEmpty --> FilterOk["Filter & Write:\nValid (Ok) Data → Sheet3"]

    FilterOk --> WriteReport["Write Error Report\n(Data\\Output\\FileError.xlsx)"]
    WriteReport --> GetCreds["Get SMTP Credentials\n(Orchestrator Asset)"]
    GetCreds --> SendSummary["📧 Send Summary Email\nwith Error Report Attached"]

    SendSummary --> BulkAdd["Bulk Add Valid Items\nto Orchestrator Queue"]
    BulkAdd --> EndDisp([End Dispatcher])

    style Start fill:#4CAF50,color:#fff
    style EndDisp fill:#f44336,color:#fff
```

---

### Performer Flow (REFramework State Machine)

```mermaid
stateDiagram-v2
    [*] --> Initialize

    Initialize: INITIALIZE PROCESS
    note right of Initialize
        Load Config.xlsx
        Initialize applications
        Kill processes on retry
    end note

    GetTransaction: GET TRANSACTION DATA
    note right of GetTransaction
        Get next Queue Item
        from Orchestrator
    end note

    Process: PROCESS TRANSACTION
    note right of Process
        Validate fields (Name, Dept, EmpCode, DOJ, BloodGroup)
        Open Word template (IdForm.docx)
        Replace placeholders & photo
        Save as .docx & export as .pdf
        Email ID card (PDF) via SMTP
        Log result with timestamp
    end note

    EndProcess: END PROCESS
    note right of EndProcess
        Close Word application
        Close all applications
    end note

    Initialize --> GetTransaction: Success
    Initialize --> [*]: InitializationError (Max Retries)

    GetTransaction --> Process: TransactionItem != Nothing
    GetTransaction --> EndProcess: No More Items

    Process --> GetTransaction: Success / Business Exception
    Process --> Initialize: System Exception (Retry)

    EndProcess --> [*]
```

---

## Transaction Data Fields

The following employee data fields are processed for each transaction:

| Field | Source Column | Word Placeholder | Validation |
|---|---|---|---|
| **Name** | `Name` | `_Name` | Required — throws `BusinessRuleException` if blank |
| **Department** | `Department` | `_Department` | Required — throws `BusinessRuleException` if blank |
| **Employee Code** | `EmpCode` | *(used for image lookup & file naming)* | Required — throws `BusinessRuleException` if blank |
| **Date of Joining** | `DOJ` | `_DOJ` | Required — throws `BusinessRuleException` if blank |
| **Blood Group** | `BloodGroup` | `_BloodGrp` | Required — throws `BusinessRuleException` if blank |
| **Emergency Number** | Config asset | `_Emergency` | Pulled from `Config.xlsx` |
| **Employee Photo** | `{EmpCode}.jpg` | Alt-text `PHOTO` | Resolved from `ImageFolderPath` in config |

---

## Project Structure

```
REF_IdCaredGenerator/
├── Main.xaml                          # Entry point — REFramework State Machine (Performer)
├── Dispatcher.xaml                    # Dispatcher — reads, validates, queues data
├── project.json                       # UiPath project manifest & dependencies
│
├── Data/
│   ├── Config.xlsx                    # Settings, Constants, Assets configuration
│   ├── IdForm.docx                    # Word template with placeholders for ID card
│   ├── Input/
│   │   └── Data.xlsx                  # Input employee data (Sheet: CardData)
│   ├── Output/                        # Generated ID cards (.docx & .pdf) + Error reports
│   └── Temp/                          # Temporary working files
│
├── Framework/                         # REFramework workflow files
│   ├── InitAllSettings.xaml           # Loads Config.xlsx into dictionary
│   ├── InitAllApplications.xaml       # Opens required applications
│   ├── GetTransactionData.xaml        # Fetches next queue item from Orchestrator
│   ├── Process.xaml                   # Core business logic (ID card generation)
│   ├── SetTransactionStatus.xaml      # Updates queue item status (Success/Failed)
│   ├── RetryCurrentTransaction.xaml   # Handles retry logic for system exceptions
│   ├── CloseAllApplications.xaml      # Graceful application closure
│   ├── KillAllProcesses.xaml          # Force-kills processes on retry
│   └── TakeScreenshot.xaml            # Captures screenshot on exception
│
├── Tests/                             # Unit test cases
│   ├── MainTestCase.xaml
│   ├── InitAllSettingsTestCase.xaml
│   ├── InitAllApplicationsTestCase.xaml
│   ├── GetTransactionDataTestCase.xaml
│   ├── ProcessTestCase.xaml
│   ├── WorkflowTestCaseTemplate.xaml
│   └── Tests.xlsx                     # Test data
│
├── Documentation/
│   └── REFramework Documentation-EN.pdf
│
├── Exceptions_Screenshots/            # Auto-captured screenshots on exceptions
└── LICENSE
```

---

## Dependencies

| Package | Version |
|---|---|
| `UiPath.Excel.Activities` | 3.4.1 |
| `UiPath.Word.Activities` | 2.4.1 |
| `UiPath.Mail.Activities` | 2.7.10 |
| `UiPath.System.Activities` | 26.2.0 |
| `UiPath.UIAutomation.Activities` | 26.1.0-preview |
| `UiPath.Testing.Activities` | 25.10.1 |

---

## Configuration

All process settings are managed via `Data/Config.xlsx`, which contains the following sheets:

- **Settings** — File/folder paths, sheet names, queue configuration
- **Constants** — Static values (emergency number, email body, SMTP config, etc.)
- **Assets** — Orchestrator asset names (e.g., `Sender_Gmail` credential)

### Key Config Parameters

| Parameter | Description |
|---|---|
| `OrchestratorQueueName` | Name of the Orchestrator Queue used for dispatching |
| `OrchestratorQueueFolder` | Orchestrator folder containing the queue |
| `TemplatePath` | Path to the Word template (`IdForm.docx`) |
| `ImageFolderPath` | Folder containing employee photos (`{EmpCode}.jpg`) |
| `FolderForDoes` | Output folder for generated `.docx` ID cards |
| `FolderForPdf` | Output folder for generated `.pdf` ID cards |
| `Gmail_SMTP_Server` | SMTP server address for email |
| `Gmail_SMTP_Port` | SMTP port number |
| `Sender_Gmail` | Orchestrator credential asset for email authentication |
| `Reciver` | Recipient email address |
| `EmailSubject` / `EmailBody` | Email content for the dispatcher summary report |
| `EmergencyNumber` | Emergency contact number placed on the ID card |

---

## How to Run

### Prerequisites

- **UiPath Studio** 26.0+ (Windows target framework)
- **UiPath Orchestrator** with a configured Queue
- **Microsoft Word** installed on the robot machine
- Employee photo images placed in the configured `ImageFolderPath`
- SMTP credentials stored as an Orchestrator Credential asset

### Execution Steps

1. **Configure** — Update `Data/Config.xlsx` with the correct file paths, queue name, SMTP settings, and asset names.
2. **Prepare Input** — Place employee data in `Data/Input/Data.xlsx` (Sheet: `CardData`) with columns: `No`, `Name`, `Department`, `EmpCode`, `DOJ`, `BloodGroup`.
3. **Run Dispatcher** — Execute `Dispatcher.xaml` to validate data, generate the error report, send the summary email, and upload valid records to the Orchestrator Queue.
4. **Run Performer** — Execute `Main.xaml` (the REFramework entry point) to process each queue item, generate ID cards, and email them.

---

## Exception Handling

```mermaid
flowchart TD
    TX["Process Transaction"] --> BRE{"Business Rule\nException?"}
    BRE -- "Yes" --> Skip["Skip Transaction\n(Mark as Failed)"]
    Skip --> Next["Get Next\nTransaction"]

    BRE -- "No" --> SYS{"System\nException?"}
    SYS -- "Yes" --> Screenshot["📸 Take Screenshot"]
    Screenshot --> RetryCheck{"Max Retries\nReached?"}
    RetryCheck -- "No" --> Retry["Retry Transaction\n(Re-Initialize)"]
    RetryCheck -- "Yes" --> Fail["Mark as Failed\n& Stop"]

    SYS -- "No" --> Success["✅ Mark as\nSuccessful"]
    Success --> Next

    Retry --> Next

    style Success fill:#4CAF50,color:#fff
    style Fail fill:#f44336,color:#fff
    style Skip fill:#FF9800,color:#fff
```

- **Business Rule Exceptions** — Invalid or missing data fields (Name, Department, EmpCode, DOJ, BloodGroup, Photo). The transaction is skipped and marked as failed.
- **System Exceptions** — Unexpected errors (application crashes, file access issues). The bot takes a screenshot, kills all processes, re-initializes, and retries the transaction up to a configurable maximum.

---

## License

This project is licensed under the MIT License — see the [LICENSE](file:///d:/REF_IdCaredGenerator/LICENSE) file for details.
