import difflib

# Define standardized concept keys and their common keyword aliases
STANDARD_CONCEPTS = {
    "CUSTOMER": [
        "customer", "client", "buyer", "dealer", "account name", 
        "customer name", "client name", "merchant", "party name", "customer_name"
    ],
    "REVENUE": [
        "amount", "net amount", "sales", "revenue", "invoice value", 
        "sales value", "net amt", "billing", "turnover", "value", 
        "transaction amount", "amount in rs", "amount in usd", "net_amount"
    ],
    "DATE": [
        "date", "invoice date", "transaction date", "txn date", 
        "booking date", "value date", "period", "day", "month", "year", 
        "maturity date", "due date", "date_of_transaction"
    ],
    "QUANTITY": [
        "quantity", "qty", "pieces", "volume", "units", "count", 
        "number of items", "qty_in_units", "quantity_sold"
    ],
    "PRICE": [
        "price", "rate", "unit price", "tariff", "cost", "roi", 
        "interest rate", "unit_price", "interest_rate"
    ],
    "PRODUCT": [
        "product", "item", "sku", "material", "commodity", 
        "service", "product name", "item description", "product_name"
    ]
}

def clean_concept_str(s: str) -> str:
    """Normalize string for robust fuzzy comparison."""
    if not s:
        return ""
    # Convert to lowercase and remove spaces, dashes, underscores
    return "".join(c for c in str(s).lower() if c.isalnum())

def get_similarity_score(s1: str, s2: str) -> float:
    """Calculates string similarity ratio using difflib SequenceMatcher."""
    clean1 = clean_concept_str(s1)
    clean2 = clean_concept_str(s2)
    if not clean1 or not clean2:
        return 0.0
    if clean1 == clean2:
        return 1.0
    if clean1 in clean2 or clean2 in clean1:
        return 0.9  # Substring matches get high score
    return difflib.SequenceMatcher(None, clean1, clean2).ratio()

def suggest_normalization(col_name: str, threshold: float = 0.65) -> dict:
    """
    Compares column header against aliases and returns the best matching
    standardized concept, if the confidence ratio exceeds the threshold.
    """
    best_concept = None
    best_alias = None
    max_score = 0.0
    
    for concept, aliases in STANDARD_CONCEPTS.items():
        for alias in aliases:
            score = get_similarity_score(col_name, alias)
            if score > max_score:
                max_score = score
                best_concept = concept
                best_alias = alias
                
    confidence_pct = int(max_score * 100)
    
    if max_score >= threshold:
        return {
            "suggested_concept": best_concept,
            "confidence": confidence_pct,
            "matched_alias": best_alias,
            "status": "possible_match"
        }
        
    return {
        "suggested_concept": None,
        "confidence": confidence_pct,
        "matched_alias": None,
        "status": "low_confidence"
    }

def map_table_headers(headers: list[str]) -> dict:
    """Suggests semantic mappings for all headers in a table."""
    mappings = {}
    for h in headers:
        mappings[h] = suggest_normalization(h)
    return mappings
