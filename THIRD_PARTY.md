# External libraries

The generator and refresh engine use dependencies installed through requirements.txt. These dependencies retain their own licenses; no project license is assigned here.

- NumPy: BSD-3-Clause. https://numpy.org/doc/stable/license.html
- SciPy: BSD-3-Clause (and bundled component notices). https://scipy.org/
- XlsxWriter: BSD-2-Clause. https://github.com/jmcnamara/XlsxWriter
- pyOpenVBA: MIT. https://github.com/WilliamSmithEdward/pyOpenVBA
- pywin32: Python Software Foundation license. https://github.com/mhammond/pywin32

The workbook's macro packaging is generated through the documented pyOpenVBA create_new / set_module API and XlsxWriter add_vba_project / insert_button API. No third-party sample macro is used as application logic.
