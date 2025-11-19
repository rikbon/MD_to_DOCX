import os
import subprocess
import sys

def build():
    """
    Builds the standalone executable.
    """
    print("Installing dependencies...")
    try:
        subprocess.run([sys.executable, "-m", "pip", "install", "-r", "requirements.txt"], check=True)
    except subprocess.CalledProcessError as e:
        print(f"Error installing dependencies: {e}")
        sys.exit(1)

    print("Building executable...")
    try:
        subprocess.run([sys.executable, "-m", "PyInstaller", "--onefile", "--name", "md_to_docx", "convert.py"], check=True)
    except subprocess.CalledProcessError as e:
        print(f"Error building executable: {e}")
        sys.exit(1)

    print("\nBuild complete.")
    print(f"The executable can be found in the '{os.path.join(os.getcwd(), 'dist')}' directory.")

if __name__ == "__main__":
    build()
