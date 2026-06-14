import polars as pl
from pathlib import Path
from F1_exploration.LocalImportModule import FileImporter

class CSVBatchImporter(FileImporter):
    """class qui va me permetre d importer et de concatener les csv se trouvant dans un meme dossier
        et qui possedent les mêmes entetes, les mêmes colonnes, même schema
    """
    def __init__(self, **kwargs):
        super().__init__(**kwargs)

    def convert_to_float(self,df):
        for col in df.columns:
            if df[col].dtype != pl.String:
                df = df.with_columns(pl.col(col).cast(pl.Float64))
        return df

    def concat_csv_containing(self,directory_path,filename_string,separator=",",output_path="",csv_file_name="",export_format="csv"):
        """
        Concatène tous les fichiers CSV dans un dossier local contenant une sous-chaîne dans leur nom.
        Tous les fichiers doivent avoir les mêmes colonnes
        """
        directory = Path(directory_path)
        if not directory.is_dir():
            raise NotADirectoryError("Le chemin spécifiéé n'est pas un dossier valide")
        matching_files = list(directory.glob(f"*{filename_string}*.csv"))
        if not matching_files:
            raise FileNotFoundError(f"Aucun fichier CSV contenant '{filename_string}' trouvé dans {directory}")
        
        l_df = []
        columns_reference = None


        for csv_file in matching_files:
            print(csv_file)
            df = pl.read_csv(str(csv_file),separator=separator)
            if columns_reference is None:
                columns_reference = df.columns
            elif df.columns != columns_reference:
                raise ValueError(
                    f"Colonnes différentes dans le fichier {csv_file.name} : {df.columns} != {columns_reference}"
                )
            l_df.append(df)
        l_df = [self.convert_to_float(df) for df in l_df]
        df_out = pl.concat(l_df)
        output_path = Path(output_path)/csv_file_name
        if export_format=="csv":
            df_out.write_csv(output_path)
        elif export_format == "parquet":
            df_out.write_parquet(output_path)
        else:
            pass
        return df_out


if __name__=="__main__":
    csv_bath = CSVBatchImporter()
    directory_path = r'C:\Users\traj_\OneDrive - ALTEN Group\Documents\F1'
    output_path = r'C:\Users\traj_\Documents\F1_output'
    """
    filename_string = "ParticipantData"
    df_participant = csv_bath.concat_csv_containing(directory_path,filename_string,output_path=output_path,csv_file_name="ParticipantData.csv")
    
    filename_string = "RaceTime"
    df_racetime = csv_bath.concat_csv_containing(directory_path,filename_string,output_path=output_path,csv_file_name="RaceTimeData.csv")

    filename_string = "SessionData"
    df_session = csv_bath.concat_csv_containing(directory_path,filename_string,output_path=output_path,csv_file_name="SessionData.csv")
    """
    filename_string  = "TelemetryData"
    df_telemetry = csv_bath.concat_csv_containing(directory_path,filename_string,output_path=output_path,csv_file_name="Telemetry_Data.csv",export_format="csv")
 
    
    