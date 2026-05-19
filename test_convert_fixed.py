import subprocess
import os
import shutil

input_file = "/home/ghost/Downloads/MUT-all-Programmes.pdf"
output_dir = "/home/ghost/Storage"
output_file = os.path.join(output_dir, "MUT-all-Programmes_test_converted.docx")

print(f"Input: {input_file}")
print(f"Output: {output_file}")

if os.path.exists(input_file):
    print(f"Input file exists: {os.path.getsize(input_file)} bytes")
else:
    print("Input file NOT found!")
    exit(1)

# Try libreoffice conversion
cmd = ['libreoffice', '--headless', '--convert-to', 'docx', '--outdir', output_dir, input_file]
print(f"\nRunning: {' '.join(cmd)}")

result = subprocess.run(cmd, capture_output=True, text=True)
print(f"Return code: {result.returncode}")
print(f"STDOUT: {result.stdout}")
print(f"STDERR: {result.stderr}")

# Check what files were created
print(f"\nFiles in {output_dir}:")
for f in os.listdir(output_dir):
    if 'MUT' in f or 'docx' in f:
        full_path = os.path.join(output_dir, f)
        print(f"  {f} - {os.path.getsize(full_path)} bytes")

# The file might have been saved with original name
expected = os.path.join(output_dir, "MUT-all-Programmes.docx")
if os.path.exists(expected):
    print(f"\nFound file: {expected}")
    print(f"Size: {os.path.getsize(expected)} bytes")
