import subprocess
import os

input_file = "/home/ghost/Documents/MUT-all-Programmes.pdf"
output_dir = "/home/ghost/Storage"
output_file = os.path.join(output_dir, "MUT-all-Programmes_test.docx")

print(f"Input: {input_file}")
print(f"Output: {output_file}")

# Check if input exists
if os.path.exists(input_file):
    print(f"Input file exists: {os.path.getsize(input_file)} bytes")
else:
    print("Input file NOT found!")
    # Try to find the PDF
    print("\nSearching for MUT PDF files...")
    os.system("find /home/ghost -name '*.pdf' 2>/dev/null | grep -i mut | head -5")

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
    print(f"  {f}")
    
print(f"\nFiles in /home/ghost/Documents:")
for f in os.listdir("/home/ghost/Documents"):
    if 'MUT' in f or 'mut' in f or 'docx' in f:
        print(f"  {f}")
