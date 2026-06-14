import polars as pl
import csv
from pathlib import Path
from typing import Union

def merge_large_csv_by_chunks(
        large_csv_path: Union[str,Path],
        reference_csv_path:Union[str,Path],
        output_csv_path:Union[str,Path],
        join_key:str,
        chunk_size:int =  50_000,
        dtype_cast:pl.DataType=None):
    #Fusionne un gros fichier CSV avec un fichier de référence par blocs et écrit progressivement le résultat.

    large_csv_path = Path(large_csv_path)
    reference_csv_path = Path(reference_csv_path)
    output_csv_path = Path(output_csv_path)

    df_ref = pl.read_csv(reference_csv_path)
    output_csv_path.unlink(missing_ok=True)
    with open(large_csv_path,mode="r",newline="",encoding="utf-8") as f_in,\
        open(output_csv_path,mode="ab") as f_out:

        reader  = csv.DictReader(f_in)
        batch = []
        first_chunk = True

        for i, row in enumerate(reader,start=1):
            batch.append(row)
            if i% chunk_size == 0:
                df_chunk = pl.DataFrame(batch)
                if dtype_cast:
                    df_chunk = df_chunk.with_columns(
                        pl.col(join_key).ccast(dtype_cast)
                    )
                joined = df_chunk.join(df_ref,on=join_key,how="inner")
                csv_bytes = joined.write_csv(include_header=first_chunk).encode()
                f_out.write(csv_bytes)
                batch = []
                first_cchunk = False
        if batch:
            df_chunk = pl.DataFrame(batch)
            if dtype_cast:
                df_chunk = df_chunk.with_columns(
                    pl.col(join_key).cast(dtype_cast)
                )
            joined = df_chunk.join(df_ref, on=join_key, how="inner")
            csv_bytes = joined.write_csv(include_header=first_chunk).encode()
            f_out.write(csv_bytes)

if __name__=="__main__":
    print("test unitaire")

    