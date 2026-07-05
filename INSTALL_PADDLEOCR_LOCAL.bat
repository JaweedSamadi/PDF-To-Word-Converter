@echo off
setlocal

echo Installing local offline PaddleOCR dependencies for PDF To Word...
echo This script uses stable versions tested for this project.
echo.

python --version
if errorlevel 1 (
  echo Python was not found. Install Python 3.10 x64 and add it to PATH.
  pause
  exit /b 1
)

echo Upgrading pip...
python -m pip install --upgrade pip

echo Removing incompatible packages...
python -m pip uninstall paddlepaddle paddleocr numpy opencv-python opencv-contrib-python opencv-python-headless fitz frontend tools -y

echo Installing stable PaddleOCR stack...
python -m pip install "numpy>=1.26.0,<2.0"
python -m pip install paddlepaddle==2.6.2
python -m pip install opencv-python==4.6.0.66 opencv-contrib-python==4.6.0.66
python -m pip install paddleocr==2.7.0.3
python -m pip install PyMuPDF==1.20.2

echo Re-pinning NumPy below 2.0 for PaddleOCR compatibility...
python -m pip install --force-reinstall "numpy>=1.26.0,<2.0"

echo Installing optional RTL/bidi support packages...
python -m pip install python-bidi arabic-reshaper 2>nul
echo (RTL packages are optional - the app works without them)

echo.
echo Testing installation...
python -c "import sys, numpy; print('numpy', numpy.__version__); sys.exit(0 if int(numpy.__version__.split('.')[0]) < 2 else 2)"
if errorlevel 1 (
  echo.
  echo NumPy 2.x is installed, but this PaddleOCR stack requires NumPy 1.26.x.
  echo Run: python -m pip install --force-reinstall "numpy>=1.26.0,<2.0"
  pause
  exit /b 1
)

python -c "import numpy, cv2, paddle; from paddleocr import PaddleOCR; import fitz; print('numpy', numpy.__version__); print('cv2', cv2.__version__); print('paddle', paddle.__version__); print('paddleocr ok'); print('fitz open:', hasattr(fitz,'open'))"
if errorlevel 1 (
  echo.
  echo Installation test failed. Check the messages above.
  echo If the error mentions np.sctypes or NumPy 2.0, run:
  echo python -m pip install --force-reinstall "numpy>=1.26.0,<2.0"
  pause
  exit /b 1
)

echo.
echo DONE. PaddleOCR is installed. After first model download, the app can work offline.
pause
