import pandas as pd
import mysql.connector
from sqlalchemy import create_engine
from F1_exploration.LocalImportModule import FileImporter

class DatabaseUploader:
    def __init__(self,user, password,host,database,port=3306):
        self.user = user
        self.password = password
        self.host = host
        self.database = database
        self.port = port
        self.engine = self.create_connection()

    def create_connection(self):
        try:
            engine = create_engine(f"mysql+mysqlconnector://{self.user}:{self.password}@{self.host}:{self.port}/{self.database}")
            return engine
        except Exception as e:
            raise ConnectionError(f"Erreur de c onnexion à la base de données : {e}")
    def upload_df(self, df_polars,table_name,if_exists='append'):
        """
        remarque: envoe le dataframe polars dans le base mysql, si la table exist =>append,
        sinon replace
        """
        df_pandas = df_polars.to_pandas()
        try:
            df_pandas.to_sql(name=table_name,
                             con=self.engine,
                             index=False,
                             if_exists=if_exists)
            print(f"upload vers la table '{table_name} réussi.")
        except Exception as e:
            raise RuntimeError(f"Erreur lors de l'upload : {e}")
    def upload_csv_çin_batches(self,csv_patch,table_name,batch_size,if_exist="append"):
        """
            Lit le csv par morceaux et l'envoie directement dans la bdd par batch
        """
        try:
            for chunck in pd.read_csv(csv_path,batch_size):
                self.upload_df(chunck,table_name,if_exists="append")
            print(f"Upload du fichier csv '{csv_path}' en batch réussi.")
        except Exception as e:
            raise RuntimeError(f"Erreur lors dde l'upload du '{csv_path}'.")
                  

if __name__=="__main__":
    csv_path = r'C:\Users\traj_\Documents\F1_output\Telemetry_Data.csv'
    importer = FileImporter()
    df_test = importer.import_csv_from_local(absolute_path=csv_path)
    uploader = DatabaseUploader(
        user="roor",
        password="",
        host="localhost",
        database="formula_one"
    )
    #uploader.upload_df(df_test,table_name="Telemetry_Data")
    uploader.upload_csv_çin_batches(csv_path,"Telemetry_Data",10000,if_exist="append")