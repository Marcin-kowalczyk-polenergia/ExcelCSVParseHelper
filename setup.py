from setuptools import setup, find_packages

setup(
    name="ExcelCSVParseHelper",
    version="1.3.6",
    author="Marcin Kowalczyk",
    license="MIT",
    project_urls={
        "Source": "https://github.com/Marcin-kowalczyk-polenergia/ExcelCSVParseHelper",
        "Issues": "https://github.com/Marcin-kowalczyk-polenergia/ExcelCSVParseHelper/issues",
        "Changelog": "https://github.com/Marcin-kowalczyk-polenergia/ExcelCSVParseHelper/blob/main/CHANGELOG.md",
    },
    description="Lightweight helper library for parsing and manipulating Excel and CSV files easily.",
    long_description=open("README.md", encoding="utf-8").read(),
    long_description_content_type="text/markdown",
    packages=find_packages(exclude=("tests", "tests.*")),
    install_requires=[
        "pandas>=2.0",
        "openpyxl>=3.1.5",
        "LockFileSemaphore>=3.1.3",
        "psutil; platform_system == 'Windows'",
        "pywin32; platform_system == 'Windows'",
    ],
    python_requires=">=3.11",
    
    classifiers=[
        "Programming Language :: Python :: 3",
        "Programming Language :: Python :: 3 :: Only",
        "Operating System :: OS Independent",
        "Operating System :: Microsoft :: Windows",
        "Operating System :: MacOS",
        "Operating System :: POSIX :: Linux",
    ],
)
