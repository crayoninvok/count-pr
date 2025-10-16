import pandas as pd
from typing import Tuple, Dict, List

# Define transaction ranges with Indonesian labels
TRANSACTION_RANGES = [
    (0, 1, '0 - 1'),
    (2, 100000, '2 - 100.000'),
    (100001, 500000, '100.001 - 500.000'),
    (500001, 1000000, '500.001 - 1.000.000'),
    (1000001, 5000000, '1.000.001 - 5.000.000'),
    (5000001, 10000000, '5.000.001 - 10.000.000'),
    (10000001, 50000000, '10.000.001 - 50.000.000'),
    (50000001, float('inf'), 'Di atas 50.000.001')
]

REQUIRED_COLUMNS = {'pr_code', 'qty_po', 'cost_pr', 'doc_status'}

def validate_dataframe(df: pd.DataFrame) -> str:
    """
    Validate that the dataframe contains all required columns.
    
    Args:
        df: The input dataframe
        
    Returns:
        Error message string if validation fails, empty string if successful
    """
    missing_cols = REQUIRED_COLUMNS - set(df.columns)
    if missing_cols:
        return f"Missing required columns: {', '.join(missing_cols)}"
    return ""

def calculate_pr_counts(df: pd.DataFrame) -> Tuple[Dict[str, int], Dict, pd.DataFrame]:
    """
    Calculate PR counts by transaction range with comprehensive statistics.
    
    Args:
        df: DataFrame containing PR data with columns: pr_code, qty_po, cost_pr, doc_status
        
    Returns:
        Tuple containing:
        - Dictionary with range labels and PR counts
        - Dictionary with comprehensive summary statistics
        - DataFrame with detailed PR breakdown
    """
    # Filter for approved documents only
    df_approved = df[df['doc_status'] == 'APPROVED'].copy()
    
    if df_approved.empty:
        empty_breakdown = pd.DataFrame(columns=['PR Code', 'Quantity', 'Cost', 'Total Value', 'Range'])
        return {label: 0 for _, _, label in TRANSACTION_RANGES}, {
            'total_approved_prs': 0,
            'total_value': 0,
            'avg_value_per_pr': 0,
            'min_value_per_pr': 0,
            'max_value_per_pr': 0,
            'total_quantity': 0,
            'status_distribution': {},
            'total_records': 0
        }, empty_breakdown
    
    # Deduplicate by PR code: sum quantities, average cost
    df_unique = df_approved.groupby('pr_code').agg({
        'qty_po': 'sum',
        'cost_pr': 'mean'
    }).reset_index()
    
    # Calculate total transaction value per PR
    df_unique['total_value'] = df_unique['qty_po'] * df_unique['cost_pr']
    
    # Initialize counts dictionary
    pr_counts = {label: 0 for _, _, label in TRANSACTION_RANGES}
    
    # Assign each PR to its range
    df_unique['Range'] = ''
    
    for lower, upper, label in TRANSACTION_RANGES:
        if label == 'Di atas 50.000.001':
            mask = df_unique['total_value'] > 50000001
        else:
            mask = (df_unique['total_value'] >= lower) & (df_unique['total_value'] <= upper)
        
        df_unique.loc[mask, 'Range'] = label
        pr_counts[label] = mask.sum()
    
    # Prepare breakdown dataframe
    breakdown_df = df_unique[['pr_code', 'qty_po', 'cost_pr', 'total_value', 'Range']].copy()
    breakdown_df.columns = ['PR Code', 'Quantity', 'Cost', 'Total Value', 'Range']
    
    # Calculate comprehensive summary statistics
    total_value = df_unique['total_value'].sum()
    total_prs = len(df_unique)
    total_quantity = df_unique['qty_po'].sum()
    
    avg_value = total_value / total_prs if total_prs > 0 else 0
    min_value = df_unique['total_value'].min() if total_prs > 0 else 0
    max_value = df_unique['total_value'].max() if total_prs > 0 else 0
    
    # Calculate status distribution
    status_dist = df['doc_status'].value_counts().to_dict()
    
    summary_stats = {
        'total_approved_prs': total_prs,
        'total_value': total_value,
        'avg_value_per_pr': avg_value,
        'min_value_per_pr': min_value,
        'max_value_per_pr': max_value,
        'total_quantity': total_quantity,
        'status_distribution': status_dist,
        'total_records': len(df)
    }
    
    return pr_counts, summary_stats, breakdown_df

def get_range_statistics(breakdown_df: pd.DataFrame, range_label: str) -> Dict:
    """
    Get detailed statistics for a specific transaction range.
    
    Args:
        breakdown_df: DataFrame with PR breakdown data
        range_label: The transaction range label
        
    Returns:
        Dictionary with statistics for the range
    """
    range_data = breakdown_df[breakdown_df['Range'] == range_label]
    
    if range_data.empty:
        return {
            'count': 0,
            'total_value': 0,
            'avg_value': 0,
            'min_value': 0,
            'max_value': 0,
            'total_quantity': 0
        }
    
    return {
        'count': len(range_data),
        'total_value': range_data['Total Value'].sum(),
        'avg_value': range_data['Total Value'].mean(),
        'min_value': range_data['Total Value'].min(),
        'max_value': range_data['Total Value'].max(),
        'total_quantity': range_data['Quantity'].sum()
    }