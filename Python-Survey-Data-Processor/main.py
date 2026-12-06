
import pandas as pd
from pathlib import Path
from datetime import datetime


# ==========================================
# 1. PROJECT CONFIGURATION
# ==========================================

BASE_DIR = Path(__file__).resolve().parent

INPUT_FILE = BASE_DIR / "data" / "survey_responses.csv"
OUTPUT_DIR = BASE_DIR / "output"

OUTPUT_DIR.mkdir(exist_ok=True)


# ==========================================
# 2. LOAD SURVEY DATA
# ==========================================

def load_data(file_path):

    print("\nLoading survey data...")

    if not file_path.exists():
        raise FileNotFoundError(
            f"File not found: {file_path}"
        )

    if file_path.suffix.lower() == ".csv":
        df = pd.read_csv(file_path)

    elif file_path.suffix.lower() in [".xlsx", ".xls"]:
        df = pd.read_excel(file_path)

    else:
        raise ValueError("Unsupported file format.")

    print(f"Successfully loaded {len(df)} responses.")

    return df


# ==========================================
# 3. CLEAN SURVEY DATA
# ==========================================

def clean_data(df):

    print("\nCleaning survey data...")

    original_count = len(df)

    # Clean column names
    df.columns = df.columns.str.strip()

    # Remove extra spaces from text
    for column in df.select_dtypes(include=["object", "str"]).columns:
        df[column] = df[column].str.strip()
        df[column] = df[column].replace("", pd.NA)

    # Remove duplicate respondents
    if "respondent_id" in df.columns:
        df = df.drop_duplicates(subset=["respondent_id"])
    else:
        df = df.drop_duplicates()

    duplicates_removed = original_count - len(df)

    print(f"Duplicates removed: {duplicates_removed}")

    return df, duplicates_removed


# ==========================================
# 4. ANALYZE SURVEY DATA
# ==========================================

def analyze_data(df):

    print("\nAnalyzing survey responses...")

    total_responses = len(df)

    # Count missing values
    missing_values = df.isnull().sum()

    # Calculate numerical statistics
    numeric_columns = df.select_dtypes(include="number")

    numeric_summary = numeric_columns.describe()

    # Analyze categorical answers
    categorical_columns = df.select_dtypes(
        include=["object", "category"]
    )

    categorical_summary = {}

    for column in categorical_columns.columns:

        categorical_summary[column] = (
            df[column].value_counts(dropna=False).to_dict()
        )

    # Calculate average satisfaction
    if "satisfaction" in df.columns:
        average_satisfaction = pd.to_numeric(
            df["satisfaction"], errors="coerce"
        ).mean()
    else:
        average_satisfaction = None

    # Calculate recommendation percentage
    if "recommend" in df.columns:

        recommendations = (
            df["recommend"].astype("string").str.lower()
        )

        yes_count = (recommendations == "yes").sum()

        valid_count = recommendations.isin(
            ["yes", "no"]
        ).sum()

        recommendation_percentage = (
            yes_count / valid_count * 100
            if valid_count > 0 else 0
        )

    else:
        recommendation_percentage = None

    return {
        "total_responses": total_responses,
        "missing_values": missing_values,
        "numeric_summary": numeric_summary,
        "categorical_summary": categorical_summary,
        "average_satisfaction": average_satisfaction,
        "recommendation_percentage": recommendation_percentage
    }


# ==========================================
# 5. EXPORT CLEANED DATA TO EXCEL
# ==========================================

def export_data(df, results):

    print("\nExporting Excel spreadsheet...")

    output_file = OUTPUT_DIR / "cleaned_survey_data.xlsx"

    with pd.ExcelWriter(output_file) as writer:

        # Cleaned survey data
        df.to_excel(
            writer,
            sheet_name="Cleaned Data",
            index=False
        )

        # Numerical statistics
        results["numeric_summary"].to_excel(
            writer,
            sheet_name="Numeric Summary"
        )

        # Missing value report
        results["missing_values"].to_frame(
            name="Missing Count"
        ).to_excel(
            writer,
            sheet_name="Missing Values"
        )

        # Categorical summaries
        for column, counts in results[
            "categorical_summary"
        ].items():

            summary_df = pd.DataFrame(
                list(counts.items()),
                columns=["Answer", "Count"]
            )

            summary_df.to_excel(
                writer,
                sheet_name=f"{column[:25]} Summary",
                index=False
            )

    print(f"Excel report created: {output_file}")


# ==========================================
# 6. GENERATE TEXT REPORT
# ==========================================

def generate_report(results, duplicates_removed):

    print("\nGenerating summary report...")

    report_file = OUTPUT_DIR / "summary_report.txt"

    with open(report_file, "w", encoding="utf-8") as file:

        file.write("SURVEY DATA PROCESSING REPORT\n")
        file.write("=" * 40 + "\n")

        file.write(f"Generated: {datetime.now()}\n\n")

        file.write(
            f"Total responses: {results['total_responses']}\n"
        )

        file.write(
            f"Duplicates removed: {duplicates_removed}\n\n"
        )

        file.write("MISSING VALUES\n")
        file.write("-" * 30 + "\n")

        file.write(
            results["missing_values"].to_string()
        )

        file.write("\n\nNUMERICAL STATISTICS\n")
        file.write("-" * 30 + "\n")

        file.write(
            results["numeric_summary"].to_string()
        )

        if results["average_satisfaction"] is not None:

            file.write(
                "\n\nAverage satisfaction: "
                f"{results['average_satisfaction']:.2f}/5"
            )

        if results["recommendation_percentage"] is not None:

            file.write(
                "\nRecommendation percentage: "
                f"{results['recommendation_percentage']:.2f}%"
            )

        file.write("\n")

    print(f"Text report created: {report_file}")


# ==========================================
# 7. MAIN PROGRAM
# ==========================================

def main():

    print("=" * 45)
    print("PYTHON SURVEY DATA PROCESSOR")
    print("=" * 45)

    try:

        # Load data
        df = load_data(INPUT_FILE)

        # Clean data
        df, duplicates_removed = clean_data(df)

        # Analyze data
        results = analyze_data(df)

        # Export Excel file
        export_data(df, results)

        # Generate report
        generate_report(results, duplicates_removed)

        print("\n" + "=" * 45)
        print("PROCESSING COMPLETED SUCCESSFULLY!")
        print("=" * 45)

        print(
            f"Total responses: {results['total_responses']}"
        )

        if results["average_satisfaction"] is not None:
            print(
                f"Average satisfaction: "
                f"{results['average_satisfaction']:.2f}/5"
            )

    except Exception as error:

        print(f"\nERROR: {error}")


if __name__ == "__main__":
    main()
