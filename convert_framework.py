import pandas as pd
import json
import os

def excel_to_tree_json(excel_file_path, json_file_path):
    """
    Converts data from an Excel file into a hierarchical JSON tree structure,
    avoiding element replication.

    The structure is as follows:
    - A list of `Pillars`.
    - Each `Pillar` contains its description and a list of `Outcomes`.
    - Each `Outcome` contains its details and a list of `Indicators`.

    Args:
        excel_file_path (str): The path to the input Excel file.
        json_file_path (str): The path to the output JSON file.
    """
    # A list of required column headers. The script will check for these.
    required_columns = [
        'pillar', 'pillar_desc', 'outcome_type', 'outcome_code', 'outcome',
        'indicator', 'indicator_type', 'disaggregation', 'data_collection',
        'partner', 'definition'
    ]

    try:
        # Check if the Excel file exists
        if not os.path.exists(excel_file_path):
            raise FileNotFoundError(f"The file '{excel_file_path}' was not found.")

        # Read the first sheet of the Excel file
        df = pd.read_excel(excel_file_path)

        # Check for missing required columns before processing
        missing_columns = [col for col in required_columns if col not in df.columns]
        if missing_columns:
            raise KeyError(f"The following required columns are missing from the Excel file: {', '.join(missing_columns)}")

        # Convert all cells to strings and strip leading/trailing whitespace
        df = df.astype(str).apply(lambda x: x.str.strip())

        # Fill any missing values with an empty string
        df = df.fillna('')

        # A list to store the final hierarchical data
        final_data = []

        # A dictionary to track existing pillars and outcomes to avoid duplicates
        pillars_dict = {}

        for index, row in df.iterrows():
            pillar_name = row['pillar']
            outcome_code = row['outcome_code']

            # Find or create the pillar entry
            if pillar_name not in pillars_dict:
                new_pillar = {
                    'pillar': pillar_name,
                    'pillar_desc': row['pillar_desc'],
                    'outcomes': []
                }
                final_data.append(new_pillar)
                pillars_dict[pillar_name] = new_pillar

            pillar_entry = pillars_dict[pillar_name]

            # Find or create the outcome entry within the pillar
            outcomes_list = pillar_entry['outcomes']
            outcome_entry = next((item for item in outcomes_list if item['outcome_code'] == outcome_code), None)

            if not outcome_entry:
                outcome_entry = {
                    'outcome_type': row['outcome_type'],
                    'outcome_code': outcome_code,
                    'outcome': row['outcome'],
                    'indicators': []
                }
                outcomes_list.append(outcome_entry)

            # Create the indicator dictionary
            indicator_data = {
                'indicator': row['indicator'],
                'indicator_type': row['indicator_type'],
                'disaggregation': row['disaggregation'],
                'data_collection': row['data_collection'],
                'partner': row['partner'],
                'definition': row['definition']
            }

            # Add the indicator to the outcome
            outcome_entry['indicators'].append(indicator_data)

        # Write the final dictionary to a JSON file
        with open(json_file_path, 'w', encoding='utf-8') as json_file:
            json.dump(final_data, json_file, indent=2, ensure_ascii=False)

        print(f"Successfully converted '{excel_file_path}' to a hierarchical JSON file at '{json_file_path}'.")

    except FileNotFoundError as e:
        print(f"Error: {e}")
    except KeyError as e:
        print(f"Error: A required column is missing. Please ensure your Excel file has the correct headers. {e}")
    except Exception as e:
        print(f"An unexpected error occurred: {e}")

# --- Example Usage ---
if __name__ == "__main__":
    input_excel_file = 'prospect_indicators.xlsx'
    output_json_file = 'framework.json'

    excel_to_tree_json(input_excel_file, output_json_file)

