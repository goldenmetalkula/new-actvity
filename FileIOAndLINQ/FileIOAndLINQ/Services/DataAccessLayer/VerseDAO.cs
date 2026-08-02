/*
 * Vijesh
 * CST - 250
 * 8-1-26
 * File I/O and LINQ
 * Activity 6
 */

using System.IO;
using System.Xml.Serialization;
using FileIOAndLINQ.Models;
using OfficeOpenXml;

namespace FileIOAndLINQ.Services.DataAccessLayer
{
    class VerseDAO
    {
        // Declare class level variables
        List<VerseDataModel> _verses;

        /// <summary>
        /// Default constructor for VerseDAO
        /// </summary>
        public VerseDAO()
        {
            // Create a new List of VerseDataModels
            _verses = new List<VerseDataModel>();
            // Set the license context for EPPlus (required to use the library)
            ExcelPackage.LicenseContext = LicenseContext.NonCommercial;
        }

        /// <summary>
        /// Add a new verse to the inventory
        /// </summary>
        /// <param name="verse"></param>
        /// <returns></returns>
        public int AddVerse(VerseRequestModel verse)
        {
            // Declare and initialize
            int id = _verses.Count + 1;
            VerseDataModel newVerse = new VerseDataModel();

            // Create a new verse based on the verse request model
            newVerse = new VerseDataModel(id, verse.Book, verse.Chapter,
                verse.Verse, verse.Text, verse.Meaning, verse.Importance);
            // Add the new verse to the verses list
            _verses.Add(newVerse);
            // Return the id of the new verse
            return id;
        }

        /// <summary>
        /// Get the list of verses in the inventory
        /// </summary>
        /// <returns></returns>
        public List<VerseDataModel> GetAllVerses()
        {
            // Return the _verses list
            return _verses;
        }

        /// <summary>
        /// Get a list of the least important verses
        /// </summary>
        /// <param name="numToFind"></param>
        /// <returns></returns>
        public List<VerseDataModel> GetLeastImportantVerses(int numToFind)
        {
            // Use LINQ query syntax to order the verses and select how
            //    many are needed based on the numToFind parameter
            List<VerseDataModel> leastImportantVerses = (from verse in _verses
                                                           orderby verse.Importance
                                                           select verse).Take(numToFind).ToList();
            // Return the list of least important verses
            return leastImportantVerses;
        }

        /// <summary>
        /// Get a list of the most important verses
        /// </summary>
        /// <param name="numToFind"></param>
        /// <returns></returns>
        public List<VerseDataModel> GetMostImportantVerses(int numToFind)
        {
            // Use LINQ method syntax to order the verses and select how
            //    many are needed based on the numToFind parameter
            List<VerseDataModel> mostImportantVerses = _verses.OrderByDescending(verse => verse.Importance).Take(numToFind).ToList();
            // Return the list of most important verses
            return mostImportantVerses;
        }

        /// <summary>
        /// Write the verses list to the given file
        /// </summary>
        /// <param name="fileName"></param>
        /// <returns></returns>
        public string WriteVersesToFile(string fileName)
        {
            // Declare and initialize
            string serialized = "";

            // Excel files are handled separately since they are not plain text
            if (Path.GetExtension(fileName) == ".xlsx")
            {
                return WriteVersesToExcel(fileName);
            }

            // Create a switch based on the file extension
            switch (Path.GetExtension(fileName))
            {
                case ".txt":
                    // Loop through the _verse list
                    foreach (VerseDataModel verse in _verses)
                    {
                        // Add each verse to the serialized string
                        serialized += verse.ToString() + "\n";
                    }
                    break;

                case ".json":
                    // Use ServiceStack to serialize to json
                    serialized = ServiceStack.Text.JsonSerializer.SerializeToString(_verses);
                    break;

                case ".csv":
                    // Use ServiceStack to serialize to csv
                    serialized = ServiceStack.Text.CsvSerializer.SerializeToString(_verses);
                    break;

                case ".xml":
                    // Use the XmlSerializer to serialize the _verses list
                    XmlSerializer xmlSerializer = new XmlSerializer(typeof(List<VerseDataModel>));
                    using (StringWriter stringWriter = new StringWriter())
                    {
                        xmlSerializer.Serialize(stringWriter, _verses);
                        serialized = stringWriter.ToString();
                    }
                    break;

                default:
                    return "File not recognized";
            }
            try
            {
                // Use File.WriteAllText to send the serialized string to the file
                File.WriteAllText(fileName, serialized);
            }
            catch (Exception ex)
            {
                return ex.Message;
            }
            // Return a success message to the user
            return "The verses have been saved to your file";
        }

        /// <summary>
        /// Write the verses list to an Excel (.xlsx) file using EPPlus
        /// </summary>
        /// <param name="fileName"></param>
        /// <returns></returns>
        private string WriteVersesToExcel(string fileName)
        {
            try
            {
                // Create a new Excel package and worksheet
                using (ExcelPackage package = new ExcelPackage())
                {
                    ExcelWorksheet worksheet = package.Workbook.Worksheets.Add("Verses");

                    // Add the column headers
                    worksheet.Cells[1, 1].Value = "Id";
                    worksheet.Cells[1, 2].Value = "Book";
                    worksheet.Cells[1, 3].Value = "Chapter";
                    worksheet.Cells[1, 4].Value = "Verse";
                    worksheet.Cells[1, 5].Value = "Text";
                    worksheet.Cells[1, 6].Value = "Meaning";
                    worksheet.Cells[1, 7].Value = "Importance";

                    // Loop through the _verses list and add a row for each verse
                    int row = 2;
                    foreach (VerseDataModel verse in _verses)
                    {
                        worksheet.Cells[row, 1].Value = verse.Id;
                        worksheet.Cells[row, 2].Value = verse.Book;
                        worksheet.Cells[row, 3].Value = verse.Chapter;
                        worksheet.Cells[row, 4].Value = verse.Verse;
                        worksheet.Cells[row, 5].Value = verse.Text;
                        worksheet.Cells[row, 6].Value = verse.Meaning;
                        worksheet.Cells[row, 7].Value = verse.Importance;
                        row++;
                    }

                    // Save the workbook to the given file
                    FileInfo file = new FileInfo(fileName);
                    package.SaveAs(file);
                }
            }
            catch (Exception ex)
            {
                return ex.Message;
            }
            // Return a success message to the user
            return "The verses have been saved to your file";
        }

        /// <summary>
        /// Read verses from the given file
        /// </summary>
        /// <param name="fileName"></param>
        /// <returns></returns>
        public string ReadVersesFromFile(string fileName)
        {
            // Excel files are handled separately since they are not plain text
            if (Path.GetExtension(fileName) == ".xlsx")
            {
                return ReadVersesFromExcel(fileName);
            }

            // Declare and initialize
            string data = "";
            List<VerseDataModel> dataVerses = new List<VerseDataModel>();

            // Set up a try-catch to read files text
            try
            {
                // Get the text from the file
                data = File.ReadAllText(fileName);
            }
            catch (Exception ex)
            {
                // Return the exception message
                return ex.Message;
            }

            // Create a switch based on the file extension
            switch (Path.GetExtension(fileName))
            {
                case ".txt":
                    // Split the text file on the newline character
                    string[] lines = data.Split("\n");
                    // Loop through the array of lines
                    foreach (string line in lines)
                    {
                        // Check if each line contains data
                        if (!string.IsNullOrWhiteSpace(line))
                        {
                            // If so, convert the data to a VerseDataModel
                            //    and add it to the dataVerses list
                            dataVerses.Add(ConvertTxtToVerseDataModel(line));
                        }
                    }
                    break;

                case ".json":
                    // Deserialize the data using the JsonSerializer
                    dataVerses = ServiceStack.Text.JsonSerializer.DeserializeFromString<List<VerseDataModel>>(data);
                    break;

                case ".csv":
                    // Deserialize the data using the CsvSerializer
                    dataVerses = ServiceStack.Text.CsvSerializer.DeserializeFromString<List<VerseDataModel>>(data);
                    break;

                case ".xml":
                    // Deserialize the data using the XmlSerializer
                    XmlSerializer xmlSerializer = new XmlSerializer(typeof(List<VerseDataModel>));
                    using (StringReader stringReader = new StringReader(data))
                    {
                        dataVerses = (List<VerseDataModel>)xmlSerializer.Deserialize(stringReader);
                    }
                    break;

                default:
                    // Return the issue to the user
                    return "File not recognized";
            }
            // Loop through the dataVerses list
            foreach (VerseDataModel newVerse in dataVerses)
            {
                // Set the id for each new verse
                newVerse.Id = _verses.Count + 1;
                // Add the new verse to the _verses list
                _verses.Add(newVerse);
            }
            // Return a success message to the user
            return "The verses have been read from your file and added to the list";
        } // End of ReadVersesFromFile

        /// <summary>
        /// Read verses from an Excel (.xlsx) file using EPPlus
        /// </summary>
        /// <param name="fileName"></param>
        /// <returns></returns>
        private string ReadVersesFromExcel(string fileName)
        {
            List<VerseDataModel> dataVerses = new List<VerseDataModel>();
            try
            {
                // Open the Excel file
                using (ExcelPackage package = new ExcelPackage(new FileInfo(fileName)))
                {
                    ExcelWorksheet worksheet = package.Workbook.Worksheets[0];
                    int rowCount = worksheet.Dimension.Rows;

                    // Loop through the rows, skipping the header row
                    for (int row = 2; row <= rowCount; row++)
                    {
                        string book = worksheet.Cells[row, 2].Text;
                        int chapter = 0;
                        int.TryParse(worksheet.Cells[row, 3].Text, out chapter);
                        string verseNum = worksheet.Cells[row, 4].Text;
                        string text = worksheet.Cells[row, 5].Text;
                        string meaning = worksheet.Cells[row, 6].Text;
                        int importance = 0;
                        int.TryParse(worksheet.Cells[row, 7].Text, out importance);

                        dataVerses.Add(new VerseDataModel(0, book, chapter, verseNum, text, meaning, importance));
                    }
                }
            }
            catch (Exception ex)
            {
                return ex.Message;
            }
            // Loop through the dataVerses list
            foreach (VerseDataModel newVerse in dataVerses)
            {
                // Set the id for each new verse
                newVerse.Id = _verses.Count + 1;
                // Add the new verse to the _verses list
                _verses.Add(newVerse);
            }
            // Return a success message to the user
            return "The verses have been read from your file and added to the list";
        }

        /// <summary>
        /// Take a line from the text file and return a VerseDataModel
        /// </summary>
        /// <param name="line"></param>
        /// <returns></returns>
        public VerseDataModel ConvertTxtToVerseDataModel(string line)
        {
            // Declare and initialize
            string[] values;
            int chapter = 0, importance = 0;
            VerseDataModel verse;

            // Split the line on '* '
            values = line.Split("* ");
            // Use a try parse to parse the chapter
            int.TryParse(values[1], out chapter);
            // Parse the importance
            int.TryParse(values[5], out importance);
            // Create the new verse
            verse = new VerseDataModel(0, values[0], chapter, values[2], values[3], values[4], importance);
            // Return the verse
            return verse;
        }

        /// <summary>
        /// Calculate the total number of individual verses saved, counting
        /// verse ranges (ex. 1-3) as multiple verses
        /// </summary>
        /// <returns></returns>
        public int GetTotalVerseCount()
        {
            // Declare and initialize
            int total = 0;

            // Loop through the _verses list
            foreach (VerseDataModel verse in _verses)
            {
                // Check if the verse is a range (contains a dash)
                if (verse.Verse.Contains("-"))
                {
                    // Split the range on the dash
                    string[] range = verse.Verse.Split("-");
                    int start = 0, end = 0;
                    int.TryParse(range[0], out start);
                    int.TryParse(range[1], out end);
                    // Add the number of verses in the range to the total
                    total += (end - start + 1);
                }
                else
                {
                    // Add one verse to the total
                    total += 1;
                }
            }
            // Return the total verse count
            return total;
        }
    }
}
