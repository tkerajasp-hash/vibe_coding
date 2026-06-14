import os, csv
import polars as pl
from pathlib import Path
from msal import PublicClientApplication
from io import StringIO

class FileImporter:
    def __init__(self,onedrive_path=None):

        if onedrive_path is not None:
            self.onedrive_path = Path(onedrive_path)
        else:
            # cette partie est pour le cas où on ne veut pas que l'objet detecte automatiquement le onedrive de l'utilisateur (os.environ)
            self.user_profile = os.environ.get("USERPROFILE") or os.environ.get("Home")
            self.onedrive_path = Path(self.user_profile)/'OneDrive'
        self.onedrive_available = os.path.exists(self.onedrive_path)

    def import_from_local(self,absolute_path):
        """import de fichier text ou autre """
        return self._read_text_file(Path(absolute_path))
    
    def import_csv_from_local(self,absolute_path,separator=','):
        """import de fichier csv dans un dataframe Polars."""
        return self._read_csv_polars(Path(absolute_path),separator)
    
    def import_from_onedrive(self,relative_path):
        """importer un fichier texte depuis OneDrive."""
        if not self.onedrive_available:
            raise FileNotFoundError("Le dossier OneDrive n'est pas disponible")
        full_path = self.onedrive_path/Path(relative_path.lstrip("\\/"))
        return self._read_text_file(full_path)
    
    def import_csv_from_onedrive(self,relative_path,separator=","):
        """importer un CSV depuis OneDrive dans un DataFrame Polars."""
        if not self.onedrive_available:
            raise FileNotFoundError("Le dossier OneDrive n'est pas disponible")
        full_path = self.onedrive_path/Path(relative_path.lstrip("\\/"))
        return self._read_csv_polars(full_path,separator)
    
    def _read_text_file(self, path):
        if not path.is_file():
            raise FileNotFoundError(f"Fichier non trouvé : {path}")
        return path.read_text(encoding='utf-8')

    def _read_csv_polars(self, path, separator):
        if not path.is_file():
            raise FileNotFoundError(f"Fichier CSV non trouvé : {path}")
        return pl.read_csv(str(path), separator=separator)

if __name__ =="__main__":

    #CAS: utilisation d'un fichier dans un fichier onedrive local:
 
    #csv_path_onedrive = r'C:\Users\ric\OneDrive - ALTEN Group'
    #importer = FileImporter(onedrive_path=csv_path_onedrive)
    #df_test = importer.import_csv_from_onedrive(r"Documents\F1\ParticipantData_1087987310493855854.csv",separator=',')
    #print(df_test)
    
    # CAS : utilisation d'un fichier csv local

    csv_path = r"C:\Users\ric\Documents\ParticipantData.csv"
    importer = FileImporter()
    df_test = importer.import_csv_from_local(absolute_path=csv_path)
    print(df_test)
        
    



    