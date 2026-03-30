
import csv
import os
import pandas as pd
import re

def read_csv_headers(file_path):
    try:
        with open(file_path, mode='r', newline='') as file:
            reader = csv.reader(file)
            headers = next(reader)
            print("Headers:", headers)
    except FileNotFoundError:
        print(f"Error: The file {file_path} was not found.")
    except Exception as e:
        print(f"An error occurred: {e}")

def read_csv_and_store_values(file_path):
    data = []
    try:
        with open(file_path, mode='r', newline='') as file:
            reader = csv.DictReader(file)
            for row in reader:
                data.append(row)
    except FileNotFoundError:
        print(f"Error: The file {file_path} was not found.")
    except Exception as e:
        print(f"An error occurred: {e}")
    
    return data

def append_first_lines_to_data(data):
    for entry in data:
        if 'DocumentFields.CHPI disch FT' in entry:
            field_value = entry['DocumentFields.CHPI disch FT']
            if isinstance(field_value, str):
                cleaned_text = field_value.replace('_x000D_', '\n')
                paragraphs = cleaned_text.split('\n')
                first_lines = []
                for paragraph in paragraphs:
                    first_line = paragraph.split('.')[0].strip()
                    if first_line:
                        first_lines.append(first_line)
                entry['first-lines'] = '\n'.join(first_lines)
            else:
                print(f"Skipping non-string entry: {field_value}")
        else:
            print("Field 'DocumentFields.CHPI disch FT' not found in entry")
    return data

def process_entries(data):
    # Define search terms and corresponding boolean variables
    search_terms = {
        'meth-Hx': {
            'terms': ['methamphetamine'],
            'regex': r'\b(meth|amphetamine)\b',
            'exclusions': ['dexamphetamine', 'denies', 'nil', 'does not', 'never', 'denied']
        },
        'THC-Hx': {
            'terms': ['cannabis', 'marijuana'],
            'regex': r'\bthc\b',
            'exclusions': ['denies', 'nil', 'does not', 'never', 'denied', 'medical cannabis']
        },
        'EtOH-Hx': {
            'terms': ['alcohol use disorder', 'etoh use disorder', 'binge drinking', 'excess etoh', 'excess alcohol', 'etoh misuse', 'withdrawal symptoms', 'etoh dependence', 'alcohol dependence', 'alcohol withdrawal', 'etoh withdrawal', 'hazardous alcohol use', 'hazardous etoh use', 'heavy alcohol use', 'alcohol misuse', 'etoh misuse', 'heavy etoh use', 'etoh intoxication', 'alcohol intoxication'],
            'exclusions': ['occasional', 'nil', 'social', 'denies', 'denied', 'never']
        },
        'Other-illicit-Hx': {
            'terms': ['cocaine', 'opioid misuse', 'opioid withdrawal', 'heroin', 'mdma', 'lsd', 'magic mushroom', 'ecstasy', 'psilocybin', 'psilosybin', 'uds positive', 'fantasy', 'angel dust', 'pcp', 'opiate'],
            'regex': r'\b(ghb|dmt)\b',
            'exclusions': ['denies', 'denied', 'denys', 'never', 'nil', 'does not']
        },
        'Significant-drug-Hx': {
            'terms': ['iv drug use', 'drug induced psychosis', 'significant drug use', 'polysubstance use', 'polysubstance misuse', 'polysubstance abuse', 'addiction', 'withdrawal seizure', 'intoxication'],
            'regex': r'\bivdu\b',
            'exclusions': ['denies', 'nil', 'does not', 'never', 'denied']
        },
        'Dexamphetamine-Hx': {
            'terms': ['dexamphetamine', 'vyvanse','methylphenidate', 'methyphenidate', 'concerta'],
            'exclusions': ['denies', 'nil', 'does not', 'never', 'denied', 'declined']
        },
        'Suicide': {
            'terms': ['suicidal ideation', 'suicide', 'suicidal thoughts', 'end their life'],
            'exclusions': ['denies', 'nil', 'does not', 'never', 'denied', 'declined', 'no longer']
        },
                'Flag-hit': {
            'terms': ['substance use history', 'substance use ', 'substance abuse', 'previous misuse', 'intentional overdose', 'drug use', 'substance history', 'd+a', 'bottles of', 'recreational drugs', 'substance misuse', 'dassa', 'wine daily', 'spirits daily', 'jim bean daily', 'johnny walker daily', 'wine /day', 'spirits /day', 'illicit', 'wine per day', 'spirits per day'],
            'exclusions': ['denies', 'nil', 'does not', 'never', 'denied']
        }
    }

    for entry in data:
        if 'DocumentFields.CHPI disch FT' in entry:
            field_value = entry['DocumentFields.CHPI disch FT']
            if isinstance(field_value, str) and field_value.strip():
                cleaned_text = field_value.replace('_x000D_', '\n')
                sentences = re.split(r'(?<!\w\.\w.)(?<![A-Z][a-z]\.)(?<=\.|\?|;|\n)\s', cleaned_text)
                search_hits = []
                boolean_flags = {key: False for key in search_terms.keys()}

                for sentence in sentences:
                    sentence_lower = sentence.lower()
                    for key, criteria in search_terms.items():
                        terms = criteria.get('terms', [])
                        regex = criteria.get('regex', None)
                        exclusions = criteria.get('exclusions', [])

                        if (any(term in sentence_lower for term in terms) or (regex and re.search(regex, sentence_lower))) and not any(term in sentence_lower for term in exclusions):
                            boolean_flags[key] = True
                            search_hits.append(f'{key} hit:')
                            search_hits.append(sentence)

                # Remove empty lines from search_hits
                search_hits = [hit for hit in search_hits if hit.strip()]

                entry['search-hits'] = '\n'.join(search_hits)
                for key, value in boolean_flags.items():
                    entry[key] = value
            else:
                print(f"Skipping empty or non-string entry: {field_value}")
        else:
            print("Field 'DocumentFields.CHPI disch FT' not found in entry")

    # Remove any empty strings in 'search-hits'
    for entry in data:
        if 'search-hits' in entry:
            entry['search-hits'] = '\n'.join([hit for hit in entry['search-hits'].split('\n') if hit.strip()])

    return data


def read_xlsx_and_store_values(file_path):
    try:
        # Read the Excel file into a DataFrame
        df = pd.read_excel(file_path, engine='openpyxl')
        
        # Convert the DataFrame to a list of dictionaries
        data = df.to_dict(orient='records')
        
        return data
    except FileNotFoundError:
        print(f"Error: The file {file_path} was not found.")
    except Exception as e:
        print(f"An error occurred in read_xlsx_and_store_values: {e}")
        return []

def remove_duplicates(data):
    # Create a dictionary to store entries by MRN
    mrn_dict = {}

    # Iterate over the data to populate the dictionary
    for entry in data:
        mrn = entry.get('MRN')
        if mrn:
            if mrn not in mrn_dict:
                mrn_dict[mrn] = entry
            else:
                # Compare the boolean fields and update the original entry if needed
                for field in ['meth-Hx', 'THC-Hx', 'EtOH-Hx', 'Other-illicit-Hx', 'Significant-drug-Hx', 'Dexamphetamine-Hx']:
                    if entry.get(field, False):
                        mrn_dict[mrn][field] = True

    # Return the list of unique entries
    return list(mrn_dict.values())

def merge_demographic_data(data, demographic_data):
    # Create a list to store demographic data
    demographic_list = demographic_data

    for entry in data:
        mrn = str(int(entry.get('MRN', '')))
        for demo_entry in demographic_list:
            demo_mrn = str(int(demo_entry.get('MRN', '')))
            if mrn == demo_mrn:
                # Add demographic fields to the entry
                entry['AgeAtAdmit'] = demo_entry.get('AgeAtAdmit', entry.get('AgeAtAdmit'))
                entry['Race'] = demo_entry.get('Race', entry.get('Race'))
                entry['Gender'] = demo_entry.get('Gender', entry.get('Gender'))
                entry['VisitReason'] = demo_entry.get('VisitReason', entry.get('VisitReason'))

                # Handle LengthofStayDays and VisitCount
                if 'LengthofStayDays' in entry:
                    entry['LengthofStayDays'] += demo_entry.get('LengthofStayDays', 0)
                    entry['VisitCount'] = entry.get('VisitCount', 1) + 1
                else:
                    entry['LengthofStayDays'] = demo_entry.get('LengthofStayDays', 0)
                    entry['VisitCount'] = 1

                # Handle HadITO
                if demo_entry.get('HadITO1', '').lower() == 'yes' or demo_entry.get('HadITO2', '').lower() == 'yes' or demo_entry.get('HadITO3', '').lower() == 'yes':
                    entry['HadITO'] = True
                else:
                    entry['HadITO'] = entry.get('HadITO', False)

    return data


if __name__ == "__main__":
    
    
    file_path_discharge_summaries = 'D:\Research\modified-versions\working-directory\Workbook-3.xlsx' 
    #Needs to be the path to an excel document, see template-example-summaries.xlsx for a blank example for formatting purposes
    
    data = read_xlsx_and_store_values(file_path_discharge_summaries)

    data = append_first_lines_to_data(data)
    data = process_entries(data)
    # Optional, remove duplicates based on MRN, concatonating drug boolean fields
    data = remove_duplicates(data)
    # Read in demographic data from a CSV file
    file_path_demographic_summaries = 'D:\Research\modified-versions\working-directory\Workbook-1.xlsx'
    #Needs to be the path to an excel document, see template-example-demographics.xlsx for a blank example for formatting purposes
    demographic_data = read_xlsx_and_store_values(file_path_demographic_summaries)

    # Merge demographic data into the main data
    data = merge_demographic_data(data, demographic_data)

    # Write the modified data back to an Excel file
    output_file_path = 'D:\Research\modified-versions\working-directory\Workbook-3-with-analysis-merged-Demographic-Data-v3.xlsx'
    # This will be the path to the output file, you can change the name and location as needed
    df = pd.DataFrame(data)
    df.to_excel(output_file_path, index=False)
    print(f"Modified data written to {output_file_path}")



