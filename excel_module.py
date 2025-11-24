import win32com.client
from pathlib import Path
from typing import Dict, Optional, Union


class ExcelModule:
    """
    A class to handle Excel file conversions using COM automation.
    Provides methods to convert single excel files or all files in a folder.
    """

    type_map: Dict[str, int] = {
        ".xlsx": 51, 
        ".csv": 6
    }

    def __init__(self) -> None:
        """Initialize the Excel COM object."""
        try:
            self.excel = win32com.client.Dispatch("Excel.Application")
            try:
                self.excel.Visible = False
            except Exception:
                pass
        except Exception as e:
            raise RuntimeError(f"Failed to initialize Excel COM onject: {e}")
        
     # private method, dito lang 'to, no need gamitin sa labas   
    def _convert_file(self, src: Union[str, Path], dest_path: Optional[Union[str, Path]], fmt: str) -> None:
        """
        Core method that validates, prepares destination, and converts a file.

        Args:
            src (Union[str, Path]): Source Excel file path.
            dest_path (Optional[Union[str, Path]]): Destination folder path.
            fmt (str): Desired format extension (e.g., '.xlsx', '.csv').
        """

        src = Path(src)
        dest_path = Path(dest_path) if dest_path else None

        if fmt not in self.type_map:
            raise ValueError(f"Unsupported format: {fmt}. Supported format: {list(self.type_map.keys())} ")
        
        if dest_path and not dest_path.exists():
            dest_path.mkdir(parents=True, exist_ok=True)

        target = dest_path / src.with_suffix(fmt).name if dest_path else src.with_suffix(fmt)

        try:
            wb = self.excel.Workbooks.Open(str(src))
            wb.SaveAs(str(target), FileFormat=self.type_map[fmt])
            wb.Close(False)

            if dest_path is None and target != src and src.exists():
                src.unlink()
            
            print(f"Converted {src.name} -> {target.name}")
        except Exception as e:
            print(f"Error converting {src.name}: {e}")













    # eto lang yung public methods single_file() at in_folder()
    def single_file(self, file_path: Union[str, Path], dest_path: Optional[Union[str, Path]] = None, fmt: str = ".xlsx") -> None:
        """Convert a single Excel file to the desired format."""
        self._convert_file(file_path, dest_path, fmt)





    def in_folder(self, folder_path: Union[str, Path], dest_path: Optional[Union[str, Path]] = None, fmt: str = ".xlsx") -> None:
        """Convert all Excel files in a folder to the desired format."""
        folder = Path(folder_path)
        if not folder.is_dir():
            raise ValueError(f"{folder} is not a folder.")
        
        for f in folder.iterdir():
            if f.is_file() and f.suffix in [".xlsx", ".xls"]:
                self._convert_file(f, dest_path, fmt)














    # close excel , dont forget to use this during testing
    def __del__(self) -> None:
        """ Cleanup Excel COM object when the instance is destroyed. """
        try:
            self.excel.Quit()
        except Exception:
            pass






