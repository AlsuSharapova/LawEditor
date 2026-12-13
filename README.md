# LawEditor

LawEditor is an application for creating, editing, and converting legislative documents from Microsoft Word to XML.

## Main Window

![Main Window](Screenshots/main-window.png)

- **Add Word Document** – imports an existing Word document for editing.
- **Create Laws** – creates a new legislative document from scratch.

## Document Preview & XML Generation

![XML Generation](Screenshots/xml-generation.png)

- Displays the full text of the uploaded Word document in the left panel.
- **Generate** – converts the document into XML, displays the generated code in the right panel, and downloads the XML file.
- **Update** – opens the document in editing mode.
- **Remove** – removes the currently loaded document from the workspace.
- Supports processing text, tables, images, links, and hyperlinks.

## Document Editing

![Document Editor](Screenshots/document-editor.png)

- Displays the document as a hierarchical structure containing the introduction, chapters, sections, paragraphs, and other elements.
- Allows users to expand and collapse structural elements.
- **Add** – adds new elements to the selected position.
- **Delete** – removes selected elements.
- Allows users to edit the content of existing elements.
- **Save Changes** – saves modifications. If the editing window is closed with unsaved changes, the application prompts the user to save them.

## Technologies

- C#
- .NET
- Open XML SDK
- XML

## My Contribution

Developed as part of a university internship at the Information Resources and Technologies Department of the Milli Məclis of the Republic of Azerbaijan.

Contributed to the application's backend and domain logic, including Word document processing using the Open XML SDK.

## Getting Started

### Prerequisites

Before running the application, make sure you have installed:

- [Visual Studio 2022](https://visualstudio.microsoft.com/) with the **.NET desktop development** workload.
- [.NET 8 SDK](https://dotnet.microsoft.com/download/dotnet/8.0).
- Windows operating system.

### Installation

1. Clone the repository:

   ```bash
   git clone https://github.com/AlsuSharapova/LawEditor.git
   ```

2. Open the solution or project file (`.sln` or `.csproj`) in Visual Studio 2022.

3. Wait for NuGet packages to be restored. The required `DocumentFormat.OpenXml` package is included in the project dependencies.

4. Build the solution:
   - Select **Build → Build Solution** in Visual Studio.
   - Make sure the build completes successfully.

5. Run the application:
   - Press **F5** or select **Debug → Start Debugging**.

The LawEditor application should now launch on your Windows machine.


