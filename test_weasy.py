from weasyprint import HTML

HTML(string="<h1>Bonjour Moussa 👋</h1>").write_pdf("test.pdf")
print("PDF créé avec succès : test.pdf")
