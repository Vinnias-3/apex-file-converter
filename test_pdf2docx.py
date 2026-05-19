from pdf2docx import Converter
import os

input_file = "/home/ghost/Downloads/MUT-all-Programmes.pdf"
output_file = "/home/ghost/Storage/MUT-all-Programmes_converted_test.docx"

print(f"Converting: {input_file}")
print(f"To: {output_file}")

try:
    cv = Converter(input_file)
    cv.convert(output_file, start=0, end=None)
    cv.close()
    print("SUCCESS! File converted.")
    
    if os.path.exists(output_file):
        size = os.path.getsize(output_file)
        print(f"File created: {output_file}")
        print(f"Size: {size} bytes")
    else:
        print("ERROR: File not created!")
except Exception as e:
    print(f"ERROR: {e}")
