`public static void WriteToWorkBook(List<Contact> locationsResponse)`
        `{`
            `using (var workbook = new XLWorkbook())`
            `{`
                `var worksheet = workbook.Worksheets.Add("Sample Sheet");`
                `int rowIndex = 1;`
                `foreach (var location in locationsResponse)`
                `{`
                    `worksheet.Cell(rowIndex, 1).Value = location.Address;`
                    `worksheet.Cell(rowIndex, 2).Value = location.Distance.Text;`
                    `rowIndex++;`
                `}`

                `workbook.SaveAs("LocationResponse.xlsx");`
            `}`
        `}`