import win32com.client

word = win32com.client.Dispatch("Word.Application")
doc = word.Documents.Open(r"D:\\sample.docx")
doc.SaveAs(r"D:\\sample-pywin.pdf", FileFormat=17)
doc.Close()
word.Quit()
print("Conversion completed successfully!")