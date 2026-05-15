import pandas as pd
import streamlit as st
from io import BytesIO
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

# -----------------------------------
# Create Pivot Tables
# -----------------------------------
def create_pivot_tables(df):

    pivot_tables = {}

    column_order = ['>365', '>180', '>90', '>60', '>30', '<=30']

    # -----------------------------------
    # State Count Summary
    # -----------------------------------
    state_table = pd.pivot_table(
        df,
        values='State_Count',
        index=['State'],
        columns='Slab',
        aggfunc='sum',
        fill_value=0
    )

    state_table = state_table.reindex(columns=column_order, fill_value=0)

    state_table['Grand Total'] = state_table.sum(axis=1)

    state_table = state_table.sort_values(
        by='Grand Total',
        ascending=False
    )

    total_row = state_table.sum(axis=0)
    total_row.name = 'Total'

    state_table = pd.concat([
        state_table,
        total_row.to_frame().T
    ])

    pivot_tables['State_Count'] = state_table

    # -----------------------------------
    # Common Pivot Function
    # -----------------------------------
    def create_common_pivot(value_column):

        table = pd.pivot_table(
            df,
            values=value_column,
            index=['State', 'Cluster'],
            columns='Slab',
            aggfunc='sum',
            fill_value=0
        )

        table = table.reindex(columns=column_order, fill_value=0)

        table['Grand Total'] = table.sum(axis=1)

        total_row = table.sum(axis=0)
        total_row.name = ('Total', 'Total')

        table = pd.concat([
            table,
            total_row.to_frame().T
        ])

        return table

    # -----------------------------------
    # Physical File Discrepancy
    # -----------------------------------
    pivot_tables['Physical File Discrepancy'] = create_common_pivot('State_Count')

    # -----------------------------------
    # Critical Count
    # -----------------------------------
    pivot_tables['Critical Count'] = create_common_pivot('Critical_Count')

    # -----------------------------------
    # Non Critical Count
    # -----------------------------------
    pivot_tables['Non Critical Count'] = create_common_pivot('Non_Critical_Count')

    # -----------------------------------
    # Total Discrepancy
    # -----------------------------------
    discrepancy = pd.pivot_table(
        df,
        values=['Critical_Count', 'Non_Critical_Count'],
        index=['State', 'Cluster'],
        aggfunc='sum',
        fill_value=0
    )

    discrepancy['Grand Total'] = discrepancy.sum(axis=1)

    total_row = discrepancy.sum(axis=0)
    total_row.name = ('Total', 'Total')

    discrepancy = pd.concat([
        discrepancy,
        total_row.to_frame().T
    ])

    pivot_tables['Total Discrepancy'] = discrepancy

    return pivot_tables


# -----------------------------------
# Streamlit App
# -----------------------------------
def main():

    st.title("PHYSICAL FILE DISCREPANCY")

    uploaded_file = st.file_uploader(
        "Upload Excel File",
        type=["xlsx"]
    )

    if uploaded_file is not None:

        try:

            # Read Excel
            df = pd.read_excel(uploaded_file)

            # Clean column names
            df.columns = (
                df.columns
                .str.strip()
                .str.replace(" ", "_")
            )

            # Required columns
            required_columns = [
                'State',
                'Cluster',
                'Slab',
                'State_Count',
                'Critical_Count',
                'Non_Critical_Count'
            ]

            # Check missing columns
            missing_columns = [
                col for col in required_columns
                if col not in df.columns
            ]

            if missing_columns:
                st.error(f"Missing columns: {missing_columns}")
                st.write("Available columns:")
                st.write(df.columns.tolist())
                return

            # Clean text fields
            df['State'] = df['State'].astype(str).str.strip()
            df['Cluster'] = df['Cluster'].astype(str).str.strip()

            # Create pivot tables
            pivot_tables = create_pivot_tables(df)

            # Headers
            headers = {
                'Physical File Discrepancy': 'Physical File Discrepancy',
                'State_Count': 'Physical File Discrepancy',
                'Total Discrepancy': 'Total Discrepancy',
                'Critical Count': 'Critical Documents Pending',
                'Non Critical Count': 'Non Critical Documents Pending'
            }

            # Excel Styling
            thin_border = Border(
                left=Side(style='thin'),
                right=Side(style='thin'),
                top=Side(style='thin'),
                bottom=Side(style='thin')
            )

            header_fill = PatternFill(
                start_color="A7C6E6",
                end_color="A7C6E6",
                fill_type="solid"
            )

            output = BytesIO()

            # -----------------------------------
            # Write Excel
            # -----------------------------------
            with pd.ExcelWriter(output, engine='openpyxl') as writer:

                for sheet_name, table in pivot_tables.items():

                    # Set index names
                    if isinstance(table.index, pd.MultiIndex):
                        table.index.set_names(
                            ['State', 'Cluster'],
                            inplace=True
                        )
                    else:
                        table.index.name = 'State'

                    # Write table
                    table.to_excel(
                        writer,
                        sheet_name=sheet_name,
                        startrow=1
                    )

                    ws = writer.sheets[sheet_name]

                    # Merge Header
                    ws.merge_cells(
                        start_row=1,
                        start_column=1,
                        end_row=1,
                        end_column=ws.max_column
                    )

                    header_cell = ws.cell(row=1, column=1)

                    header_cell.value = headers[sheet_name]

                    header_cell.font = Font(
                        bold=True,
                        color="000000"
                    )

                    header_cell.alignment = Alignment(
                        horizontal='center',
                        vertical='center'
                    )

                    header_cell.fill = header_fill

                    # Style Header Row
                    for cell in ws[2]:

                        cell.font = Font(bold=True)

                        cell.fill = header_fill

                        cell.alignment = Alignment(
                            horizontal='center',
                            vertical='center'
                        )

                    # Style Total Rows
                    for row in ws.iter_rows():

                        if row[0].value == 'Total':

                            for cell in row:

                                cell.font = Font(bold=True)

                                cell.fill = header_fill

                    # Apply Borders
                    for row in ws.iter_rows():

                        for cell in row:
                            cell.border = thin_border

                    # Auto Column Width
                    for column in ws.columns:

                        max_length = 0

                        column_letter = get_column_letter(
                            column[0].column
                        )

                        for cell in column:

                            try:
                                if cell.value:
                                    max_length = max(
                                        max_length,
                                        len(str(cell.value))
                                    )
                            except:
                                pass

                        ws.column_dimensions[
                            column_letter
                        ].width = max_length + 3

            output.seek(0)

            st.download_button(
                label="Download Pivot Tables",
                data=output,
                file_name="physical_file_discrepancy.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )

        except Exception as e:

            st.error(f"Error: {str(e)}")


# -----------------------------------
# Run App
# -----------------------------------
if __name__ == "__main__":
    main()