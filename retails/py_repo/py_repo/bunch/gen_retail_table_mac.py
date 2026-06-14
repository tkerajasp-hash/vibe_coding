import pandas as pd
import numpy as np
import random
from faker import Faker
from pathlib import Path
import uuid
# Initialize Faker for generating fake data
fake = Faker()

# Set a seed for reproducibility
np.random.seed(42)

# Function to generate a dataset for products
def generate_products(num_records):
    product_ids = [i for i in range(1, num_records + 1)]  # Simple counter for unique IDs
    product_names = [fake.catch_phrase() for _ in range(num_records)]
    descriptions = [fake.text(max_nb_chars=200) for _ in range(num_records)]
    prices = [round(random.uniform(10, 1000), 2) for _ in range(num_records)]
    costs = [round(random.uniform(5, 500), 2) for _ in range(num_records)]
    categories = [fake.word() for _ in range(num_records)]

    products = pd.DataFrame({
        'ProductID': product_ids,
        'ProductName': product_names,
        'Description': descriptions,
        'Price': prices,
        'Cost': costs,
        'Category': categories
    })
    return products

def generate_suppliers(num_records):
    supplier_data = [{
        'SupplierID': i,
        'SupplierName': fake.company(),
        'ContactName': fake.name(),
        'Address': fake.address(),
        'Phone': fake.phone_number()
    } for i in range(1, num_records + 1)]

    return pd.DataFrame(supplier_data)

def generate_deliveries(num_records, supplier_ids):
    deliveries_data = [{
        'DeliveryID': i,
        'SupplierID': random.choice(supplier_ids),
        'DeliveryDate': fake.date_this_year().isoformat(),
        'Quantity': random.randint(1, 100),
        'Status': random.choice(['Delivered', 'In Transit', 'Pending'])
    } for i in range(1, num_records + 1)]

    return pd.DataFrame(deliveries_data)

def generate_sales(num_records, product_ids):
    sales_data = [{
        'SaleID': i,
        'ProductID': random.choice(product_ids),
        'SaleDate': fake.date_this_year().isoformat(),
        'Quantity': random.randint(1, 10),
        'TotalPrice': round(random.uniform(10, 1000), 2)
    } for i in range(1, num_records + 1)]

    return pd.DataFrame(sales_data)

def generate_stock_chunk(num_records, product_ids, chunk_size=100000):
    for chunk_start in range(0, num_records, chunk_size):
        chunk_end = min(chunk_start + chunk_size, num_records)
        stock_data = []
        locations = [fake.city() for _ in range(10)]  # Generate some random cities for locations

        for i in range(chunk_start, chunk_end):
            stock_data.append({
                'StockID': i,
                'ProductID': random.choice(product_ids),
                'Quantity': random.randint(0, 1000),
                'Location': random.choice(locations),
                'LastUpdated': fake.date_this_year().isoformat()
            })

        yield pd.DataFrame(stock_data)

# # Generate the products dataset
products_df = generate_products(50000000)

# # Save to CSV
#products_file_path = r'/Users/ericjasp/Library/CloudStorage/OneDrive-Ridgepoint/Documents/fake_data/products.csv'
#products_df.to_csv(products_file_path, index=False)

# print(f"Dataset saved to {products_file_path}")


# Supposons que vous avez déjà un DataFrame de produits appelé products_df
# Remplacez ceci par le chargement réel de votre fichier de produits
products_df = pd.read_csv(Path(r"/Users/ericjasp/Library/CloudStorage/OneDrive-Ridgepoint/Documents/fake_data2")/'products.csv')

# # Generate the suppliers dataset
suppliers_df = generate_suppliers(50000000)

# # Save to CSV
suppliers_file_path = r'/Users/ericjasp/Library/CloudStorage/OneDrive-Ridgepoint/Documents/fake_data2/suppliers.csv'
suppliers_df.to_csv(suppliers_file_path, index=False)

# # Generate the deliveries dataset using the supplier IDs from the suppliers dataset
deliveries_df = generate_deliveries(50000000, suppliers_df['SupplierID'].tolist())

# # Save to CSV
deliveries_file_path = r'/Users/ericjasp/Library/CloudStorage/OneDrive-Ridgepoint/Documents/fake_data2/deliveries.csv'
deliveries_df.to_csv(deliveries_file_path, index=False)

# # Generate the sales dataset using the product IDs from the products dataset
sales_df = generate_sales(50000000, products_df['ProductID'].tolist())

# # Save to CSV
sales_file_path = r'/Users/ericjasp/Library/CloudStorage/OneDrive-Ridgepoint/Documents/fake_data2/sales.csv'
sales_df.to_csv(sales_file_path, index=False) 


# Générer la table de stock
chunk_generator = generate_stock_chunk(50000000, products_df['ProductID'].tolist())
stock_df = pd.concat(chunk_generator, ignore_index=True)

# Sauvegarder dans un fichier CSV
stock_file_path = Path(r"/Users/ericjasp/Library/CloudStorage/OneDrive-Ridgepoint/Documents/fake_data2")/'stock.csv'
stock_df.to_csv(stock_file_path, index=False)

#print(f"Table de stock générée et sauvegardée sous {stock_file_path}")