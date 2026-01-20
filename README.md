# Word Interop Application

A C# application for automating Microsoft Word document processing tasks using Word Interop. This application provides a comprehensive set of methods for creating, opening, modifying, and exporting Word documents programmatically.

## Features

- **Document Creation**: Create new Word documents with custom content
- **Document Processing**: Open and process existing Word documents
- **Text Manipulation**: Replace text, insert text, and read document content
- **Formatting**: Apply font styles, sizes, bold, italic, and other formatting options
- **PDF Export**: Convert Word documents to PDF format
- **Resource Management**: Proper cleanup of COM objects and Word application instances

## Prerequisites

- **.NET 6.0 SDK** or later
- **Microsoft Word** installed on the system (required for Word Interop)
- **Windows OS** (Word Interop is Windows-specific)

## Project Structure

```
word_interop_application/
├── WordInteropApp.csproj      # Project file with dependencies
├── WordInteropService.cs       # Main service class with Word Interop methods
├── Program.cs                  # Entry point with example usage
└── README.md                   # This file
```

## Setup

1. **Clone or download** this project to your local machine

2. **Restore NuGet packages**:
   ```bash
   dotnet restore
   ```

3. **Build the project**:
   ```bash
   dotnet build
   ```

4. **Run the application**:
   ```bash
   dotnet run
   ```

## Usage

### Basic Example

```csharp
using (var wordService = new WordInteropService())
{
    // Create a new document
    var doc = wordService.CreateDocument("Hello, World!");
    
    // Save the document
    wordService.SaveDocument(doc, "output.docx");
    
    // Close the document
    wordService.CloseDocument(doc);
}
```

### Opening and Processing Documents

```csharp
using (var wordService = new WordInteropService())
{
    // Open an existing document
    var doc = wordService.OpenDocument("input.docx");
    
    // Get document text
    string text = wordService.GetDocumentText(doc);
    
    // Replace text
    wordService.ReplaceText(doc, "old text", "new text");
    
    // Save changes
    wordService.SaveDocument(doc, "output.docx");
    wordService.CloseDocument(doc);
}
```

### Text Formatting

```csharp
using (var wordService = new WordInteropService())
{
    var doc = wordService.CreateDocument("Sample text");
    
    // Format text: bold, Arial font, size 16
    wordService.FormatText(doc, "Sample text", 
        fontName: "Arial", 
        fontSize: 16, 
        bold: true);
    
    wordService.SaveDocument(doc, "formatted.docx");
    wordService.CloseDocument(doc);
}
```

### Export to PDF

```csharp
using (var wordService = new WordInteropService())
{
    var doc = wordService.CreateDocument("Document content");
    
    // Export to PDF
    wordService.ExportToPdf(doc, "output.pdf");
    
    wordService.CloseDocument(doc);
}
```

## Available Methods

### WordInteropService Class

- `CreateDocument(string? content)` - Creates a new Word document
- `OpenDocument(string filePath, bool readOnly)` - Opens an existing document
- `SaveDocument(Document, string filePath, WdSaveFormat)` - Saves a document
- `CloseDocument(Document, bool saveChanges)` - Closes a document
- `GetDocumentText(Document)` - Retrieves all text from a document
- `ReplaceText(Document, string, string, bool, bool)` - Replaces text in a document
- `InsertText(Document, string, int)` - Inserts text at a specific position
- `FormatText(Document, string, string?, float?, bool?, bool?)` - Applies formatting to text
- `GetPageCount(Document)` - Gets the number of pages in a document
- `ExportToPdf(Document, string)` - Exports a document to PDF format

## Important Notes

1. **COM Object Management**: The service properly releases COM objects to prevent memory leaks. Always use the `using` statement or call `Dispose()` when done.

2. **Word Application Visibility**: By default, Word runs invisibly. To see Word during processing, modify the `WordInteropService` constructor to set `_wordApp.Visible = true`.

3. **Error Handling**: The application includes error handling for common scenarios like missing files and Word initialization failures.

4. **Thread Safety**: Word Interop is not thread-safe. Do not use the same `WordInteropService` instance from multiple threads simultaneously.

5. **File Paths**: Ensure you have write permissions for the output directory. The application will create the `Output` directory if it doesn't exist.

## Troubleshooting

### "Failed to initialize Word application"
- Ensure Microsoft Word is installed on your system
- Check that Word is not blocked by antivirus software
- Verify that you have the necessary permissions to run Word

### "Document not found"
- Verify the file path is correct
- Check that the file exists and is accessible
- Ensure the path uses proper Windows path separators

### COM Interop Errors
- Make sure all Word documents are properly closed before disposing the service
- Avoid keeping multiple Word application instances open simultaneously

## License

This project is provided as-is for educational and development purposes.

## Contributing

Feel free to extend this application with additional Word Interop features such as:
- Table manipulation
- Image insertion
- Header/footer management
- Mail merge functionality
- Document comparison
- And more!
