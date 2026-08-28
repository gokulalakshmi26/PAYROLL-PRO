import pandas as pd
import os
import tkinter as tk
from tkinter import filedialog

MAX_ITERATIONS = 200


# ==========================================================
# SAFE GET
# ==========================================================
def safe_get(row, col, as_text=False):
    try:
        value = row[col]

        if pd.isna(value):
            return "" if as_text else 0.0

        if as_text:
            return str(value).strip()

        return float(value)

    except:
        return "" if as_text else 0.0


# ==========================================================
# GROSS UP CALCULATION
# ==========================================================
def gross_up_calculation(inclusion_0, static_exclusion, pf_rate):

    inclusion = round(inclusion_0, 2)
    iteration = 0

    pf = round(pf_rate * inclusion, 2)

    exclusion = round(
        static_exclusion + pf,
        2
    )

    if exclusion <= inclusion:

        gross = round(
            inclusion + exclusion,
            2
        )

        return (
            inclusion,
            pf,
            exclusion,
            gross,
            iteration
        )

    while iteration < MAX_ITERATIONS:

        gross = round(
            inclusion + exclusion,
            2
        )

        allowed_exclusion = round(
            gross * 0.50,
            2
        )

        excess = round(
            exclusion - allowed_exclusion,
            2
        )

        if excess <= 0:
            break

        inclusion = round(
            inclusion + excess,
            2
        )

        pf = round(
            pf_rate * inclusion,
            2
        )

        exclusion = round(
            static_exclusion + pf,
            2
        )

        iteration += 1

    gross = round(
        inclusion + exclusion,
        2
    )

    return (
        inclusion,
        pf,
        exclusion,
        gross,
        iteration
    )


# ==========================================================
# MAIN PROCESS
# ==========================================================
def process_payroll():

    root = tk.Tk()
    root.withdraw()

    # ======================================================
    # SELECT MASTER EXCEL
    # ======================================================
    input_file = filedialog.askopenfilename(
        title="Select Master Excel",
        filetypes=[
            ("Excel Files", "*.xlsx *.xls")
        ]
    )

    root.destroy()

    if not input_file:
        print("No file selected.")
        return


    # ======================================================
    # PF PERCENT INPUT
    # ======================================================
    try:

        pf_percent = float(
            input(
                "\nEnter PF % (10 or 12): "
            ).strip()
        )

    except ValueError:

        print("Invalid PF Percentage.")
        return


    if pf_percent not in [10, 12]:

        print(
            "Invalid PF Percentage. "
            "Enter only 10 or 12."
        )

        return


    PF_RATE = pf_percent / 100


    # ======================================================
    # MODE 1 PF CAP
    # ======================================================
    if pf_percent == 10:

        PF_CAP_AMOUNT = 1500.00

    elif pf_percent == 12:

        PF_CAP_AMOUNT = 1800.00


    # ======================================================
    # PF MODE INPUT
    # ======================================================
    print("\nPF MODES")

    print(
        "1 -> Minimum of "
        "(Inclusion x PF%, PF Cap)"
    )

    print(
        "2 -> Inclusion + "
        "Static Exclusion"
    )

    print(
        "3 -> Grossed-up Inclusion + "
        "Static Exclusion"
    )

    print(
        "4 -> Grossed-up Inclusion + "
        "Static Exclusion - PF"
    )


    pf_mode = input(
        "\nEnter Mode (1 / 2 / 3 / 4): "
    ).strip()


    if pf_mode not in [
        "1",
        "2",
        "3",
        "4"
    ]:

        print("Invalid Mode.")
        return


    # ======================================================
    # READ MASTER EXCEL
    # ======================================================
    try:

        df = pd.read_excel(
            input_file
        )

    except Exception as e:

        print(
            f"Unable to read Excel: {e}"
        )

        return


    df.columns = [
        str(col).strip()
        for col in df.columns
    ]


    # ======================================================
    # REQUIRED COLUMNS
    # ======================================================
    required_columns = [
        "Code",
        "Employee Name",
        "Inclusion Total",
        "Exclusion Total"
    ]


    for col in required_columns:

        if col not in df.columns:

            print(
                f"Missing Column: {col}"
            )

            return


    # ======================================================
    # RESULTS
    # ======================================================
    results = []


    # ======================================================
    # EMPLOYEE LOOP
    # ======================================================
    for _, row in df.iterrows():

        emp_code = safe_get(
            row,
            "Code",
            True
        )


        if (
            emp_code == ""
            or emp_code.lower() == "nan"
        ):

            continue


        emp_name = safe_get(
            row,
            "Employee Name",
            True
        )


        inclusion_0 = safe_get(
            row,
            "Inclusion Total"
        )


        exclusion_0 = safe_get(
            row,
            "Exclusion Total"
        )


        # ==================================================
        # MODE 1
        # PF = MINIMUM OF
        # INCLUSION x PF RATE
        # AND PF CAP
        #
        # 10% -> CAP 1500
        # 12% -> CAP 1800
        # ==================================================
        if pf_mode == "1":

            final_inclusion = inclusion_0


            calculated_pf = round(
                inclusion_0 * PF_RATE,
                2
            )


            final_pf = round(
                min(
                    calculated_pf,
                    PF_CAP_AMOUNT
                ),
                2
            )


            final_exclusion = round(
                exclusion_0 + final_pf,
                2
            )


            final_gross = round(
                final_inclusion
                + final_exclusion,
                2
            )


            iteration = 0


        # ==================================================
        # MODE 2
        # PF = INCLUSION x ENTERED PF RATE
        # NO PF CAP
        # ==================================================
        elif pf_mode == "2":

            final_inclusion = inclusion_0


            final_pf = round(
                inclusion_0 * PF_RATE,
                2
            )


            final_exclusion = round(
                exclusion_0 + final_pf,
                2
            )


            final_gross = round(
                final_inclusion
                + final_exclusion,
                2
            )


            iteration = 0


        # ==================================================
        # MODE 3
        # GROSS UP
        # ==================================================
        elif pf_mode == "3":

            (
                final_inclusion,
                final_pf,
                final_exclusion,
                final_gross,
                iteration

            ) = gross_up_calculation(

                inclusion_0,
                exclusion_0,
                PF_RATE

            )


        # ==================================================
        # MODE 4
        # GROSS UP - PF
        # ==================================================
        elif pf_mode == "4":

            (
                final_inclusion,
                final_pf,
                final_exclusion,
                _,
                iteration

            ) = gross_up_calculation(

                inclusion_0,
                exclusion_0,
                PF_RATE

            )


            final_gross = round(

                final_inclusion
                + final_exclusion
                - final_pf,

                2

            )


        # ==================================================
        # TAKE HOME
        # ==================================================
        take_home = round(

            final_gross
            - final_pf,

            2

        )


        # ==================================================
        # ADD RESULT
        # ==================================================
        results.append({

            "Code":
                emp_code,

            "Employee Name":
                emp_name,

            "Calculated Inclusion":
                round(
                    final_inclusion,
                    2
                ),

            "Calculated Exclusion":
                round(
                    final_exclusion,
                    2
                ),

            "PF Amount":
                round(
                    final_pf,
                    2
                ),

            "Gross":
                round(
                    final_gross,
                    2
                ),

            "Take Home":
                round(
                    take_home,
                    2
                ),

            "Iterations":
                iteration

        })


    # ======================================================
    # CHECK RESULTS
    # ======================================================
    if not results:

        print(
            "\nNo valid employee records found."
        )

        return


    # ======================================================
    # CREATE OUTPUT DATAFRAME
    # ======================================================
    output_df = pd.DataFrame(
        results
    )


    # ======================================================
    # OUTPUT FILE NAME
    # ======================================================
    pf_percent_text = str(
        int(pf_percent)
    )


    output_file = (

        os.path.splitext(
            input_file
        )[0]

        + f"_PF_{pf_percent_text}"

        + f"_Mode_{pf_mode}"

        + "_Output.xlsx"

    )


    # ======================================================
    # EXPORT EXCEL
    # ======================================================
    try:

        output_df.to_excel(

            output_file,

            index=False

        )

    except Exception as e:

        print(
            f"Unable to create output Excel: {e}"
        )

        return


    # ======================================================
    # SUCCESS MESSAGE
    # ======================================================
    print(
        "\nPayroll Completed Successfully"
    )


    print(
        f"PF Percentage : {pf_percent_text}%"
    )


    print(
        f"PF Mode       : {pf_mode}"
    )


    if pf_mode == "1":

        print(
            f"PF Cap        : "
            f"{PF_CAP_AMOUNT:.2f}"
        )


    print(
        f"Employees     : {len(results)}"
    )


    print(
        f"\nOutput File:\n{output_file}"
    )


    # ======================================================
    # OPEN OUTPUT EXCEL
    # ======================================================
    try:

        os.startfile(
            output_file
        )

    except Exception:

        pass


# ==========================================================
# RUN PROGRAM
# ==========================================================
if __name__ == "__main__":

    process_payroll()