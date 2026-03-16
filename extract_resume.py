from pypdf import PdfReader
reader = PdfReader('/Users/leo/Downloads/业务运营_徐芷欣.pdf')
for page in reader.pages:
    print(page.extract_text())
