from pathlib import Path
import pandas as pd

BASE_DIR = Path(__file__).resolve().parent.parent
INPUT_DIR = BASE_DIR/"data"
OUTPUT_DIR = BASE_DIR/"outputs"
def load_data(input_dir):
    return pd.read_excel(input_dir/"raw_client_sales.xlsx",sheet_name=None)

def prepare_data(jan_df, feb_df, products_df):
    merged_df = pd.concat([jan_df,feb_df],ignore_index=True)
    merged_df = merged_df.drop_duplicates("order_id",keep="first").reset_index(drop=True)  
    merged_df["city"] = merged_df["city"].str.strip().str.title()
    merged_df["amount"] = (
        merged_df["amount"]
        .astype(str)
        .str.replace("₹","", regex=False)
        .str.replace(",","", regex=False)
    )
    merged_df["amount"] = pd.to_numeric(merged_df["amount"], errors="coerce")
    merged_df.loc[(merged_df["amount"] < 0), "amount"] = 0
    merged_df["amount"] = merged_df["amount"].fillna(merged_df["amount"].median()).round(2)
    clean_dates = (
        merged_df["order_date"]
        .astype(str)
        .str.strip()
        .str.split(" ").str[0]
        .str.replace("/","-", regex=False)
    )
    parsed_iso = pd.to_datetime(clean_dates,format="%Y-%m-%d",errors="coerce")
    parsed_dmy = pd.to_datetime(clean_dates,format="%d-%m-%Y",errors="coerce")
    merged_df["order_date"] = parsed_iso.fillna(parsed_dmy)
    merged_df["order_month"] = merged_df["order_date"].dt.month_name()
    merged_df = pd.merge(
        merged_df,
        products_df,
        left_on="product_id",
        right_on="prod_id",
        how="left",
        validate="many_to_one",
        indicator=True
    ).drop(columns="prod_id")
    unmatched_df = merged_df.loc[merged_df["_merge"] == "left_only"].drop(columns="_merge").reset_index(drop=True)
    merged_df = merged_df.drop(columns="_merge")
    merged_df[["product_name","category"]] = merged_df[["product_name","category"]].fillna("Unknown")
    return merged_df,unmatched_df

def build_reports(cleaned_df):
    city_kpi = cleaned_df.groupby("city").agg(
        total_revenue=("amount", "sum"),
        avg_order_value=("amount", "mean"),
        order_count=("order_id", "count")
    ).reset_index().sort_values("total_revenue",ascending=False).round(2)
    monthly_pivot = pd.pivot_table(
        data=cleaned_df,
        index="category",
        columns="order_month",
        values="amount",
        aggfunc="sum",
        fill_value=0,
        margins=True,
        margins_name="Total"
    )
    month_order = ["January", "February", "Total"]
    monthly_pivot = monthly_pivot.reindex(columns=month_order,fill_value=0)
    
    return city_kpi,monthly_pivot

def export_outputs(cleaned_df, unmatched_df, city_kpi, monthly_pivot, output_dir):
    output_dir.mkdir(parents=True, exist_ok=True)
    unmatched_df.to_csv(output_dir/"unmatched_orders.csv",index=False,encoding="utf-8-sig")
    with pd.ExcelWriter(output_dir/"client_sales_report.xlsx", engine="openpyxl") as writer:
        cleaned_df.to_excel(writer,sheet_name="Cleaned_Orders",index=False)
        city_kpi.to_excel(writer,sheet_name="City_KPI",index=False)
        monthly_pivot.to_excel(writer,sheet_name="Monthly_Pivot",index=True)

        for sheet_name,ws in writer.sheets.items():
            ws.freeze_panes = "A2"
            for col in ws.columns:
                max_len = max(len(str(cell.value or "")) for cell in col)
                col_letter = col[0].column_letter
                ws.column_dimensions[col_letter].width = max_len + 4

def main():
    sheets = load_data(INPUT_DIR)
    jan_orders = sheets["jan_orders"]
    feb_orders = sheets["feb_orders"]
    products = sheets["products"]
    cleaned_df,unmatched_df = prepare_data(jan_orders,feb_orders,products)
    city_kpi,monthly_pivot = build_reports(cleaned_df)
    export_outputs(cleaned_df,unmatched_df,city_kpi,monthly_pivot,OUTPUT_DIR)
    print(f"Pipeline complete: {len(cleaned_df)} orders processed, {len(unmatched_df)} unmatched flagged.")
    print(f"Saved report to: {OUTPUT_DIR / 'client_sales_report.xlsx'}")

if __name__ == "__main__":
    main()
