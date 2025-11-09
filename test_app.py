import pandas as pd
from app import transform_operations

def test_transform_operations():
    # Create a sample input DataFrame
    data = {
        'Parts Code': ['Part1'],
        'Dept.1': ['Dept1'],
        'Op. Code1': ['Op1'],
        'M/C1': ['Machine1'],
        'labour_code1': [''],
        'm_units1': [1],
        'l_units1': [''],
        'Unit/HR1': [10],
        'WIP.1': ['WIP1']
    }
    for i in range(2, 11):
        data[f'Dept.{i}'] = ['']
        data[f'Op. Code{i}'] = ['']
        data[f'M/C{i}'] = ['']
        data[f'labour_code{i}'] = ['']
        data[f'm_units{i}'] = ['']
        data[f'l_units{i}'] = ['']
        data[f'Unit/HR{i}'] = ['']
        data[f'WIP.{i}'] = ['']

    input_df = pd.DataFrame(data)

    # Call the function to be tested
    output_df = transform_operations(input_df)

    # Check that the output DataFrame has the correct columns
    expected_columns = [
        "Part Code", "Alternate", "WIP", "Locator", "Operation Sequence",
        "Operation Code", "Department Code", "batch_size", "Effective Date",
        "Resource Sequence", "Resource Code", "Inverse", "Assigned Units"
    ]
    assert all(col in output_df.columns for col in expected_columns)

    # Check that the "Department Code" column is empty
    assert all(output_df["Department Code"] == "")
