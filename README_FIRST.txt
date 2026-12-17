CRV PHOTO PROCESSOR — WINDOWS BUILD PACKAGE

The application processes product URLs in column Q and inserts product photos into column A on the "Supplier's Listing" worksheet. It preserves row heights and column widths, centers photos within the existing cells, and adds a subtle grey border.

IMPORTANT:
- The source application is the same working Python/Chrome tool.
- This package includes a GitHub Actions workflow to compile a Windows standalone app in the cloud. The person using the final EXE does NOT need Python or administrator rights.
- The target computer still needs Google Chrome installed and internet access.
- Some company IT policies block unsigned EXE files. If that happens, IT may need to approve or sign the app.

TO CREATE THE EXE WITHOUT INSTALLING PYTHON ON YOUR PC:
1. Create a new GitHub repository (or use an empty one).
2. Upload all files and folders from this package, including the hidden .github folder.
3. Open the repository's Actions tab.
4. Select "Build Windows application" and click "Run workflow".
5. When it finishes, open the completed workflow run and download the artifact named CRV_Photo_Processor_Windows.
6. Extract the ZIP. Distribute the complete CRV_Photo_Processor folder to colleagues. They run CRV_Photo_Processor.exe inside it.

The application itself is built on a Windows runner by GitHub. The colleague does not install Python, pip, Playwright or any dependencies.
