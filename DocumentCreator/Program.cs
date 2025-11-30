using System;
using System.Diagnostics;

// Product Interface
public interface IDocument
{
    void Open();
    void Save();
}

// Concrete Products
public class WordDocument : IDocument
{
    public void Open()
    {
        try
        {
            Console.WriteLine("Launching Microsoft Word...");
            Process.Start(new ProcessStartInfo
            {
                FileName = "winword.exe",
                UseShellExecute = true
            });
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error opening Word: {ex.Message}");
            Console.WriteLine("Make sure Microsoft Word is installed.");
        }
    }

    public void Save()
    {
        Console.WriteLine("Word document ready to save (use Ctrl+S in Word)");
    }
}

public class ExcelDocument : IDocument
{
    public void Open()
    {
        try
        {
            Console.WriteLine("Launching Microsoft Excel...");
            Process.Start(new ProcessStartInfo
            {
                FileName = "excel.exe",
                UseShellExecute = true
            });
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error opening Excel: {ex.Message}");
            Console.WriteLine("Make sure Microsoft Excel is installed.");
        }
    }

    public void Save()
    {
        Console.WriteLine("Excel spreadsheet ready to save (use Ctrl+S in Excel)");
    }
}


public abstract class DocumentCreator
{

    public abstract IDocument CreateDocument();

    public void NewDocument()
    {
        IDocument doc = CreateDocument();
        doc.Open();
        Console.WriteLine("Document ready for editing.");
    }
}


public class WordCreator : DocumentCreator
{
    public override IDocument CreateDocument()
    {
        return new WordDocument();
    }
}

public class ExcelCreator : DocumentCreator
{
    public override IDocument CreateDocument()
    {
        return new ExcelDocument();
    }
}


public class Program
{
    public static void Main()
    {
        Console.WriteLine("=== Factory Method Pattern Demo ===");
        Console.WriteLine("This will launch Word and Excel!\n");


        DocumentCreator creator;


        Console.WriteLine("Creating Word document...");
        creator = new WordCreator();
        creator.NewDocument();
        IDocument wordDoc = creator.CreateDocument();
        wordDoc.Save();

        Console.WriteLine("\nPress any key to continue to Excel...");
        Console.ReadKey();


        Console.WriteLine("\n\nCreating Excel spreadsheet...");
        creator = new ExcelCreator();
        creator.NewDocument();
        IDocument excelDoc = creator.CreateDocument();
        excelDoc.Save();

        Console.WriteLine("\n\nPress any key to exit...");
        Console.ReadKey();
    }
}