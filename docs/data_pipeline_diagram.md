# Data Pipeline Diagram

```mermaid
flowchart LR
    A[retail_sales.csv] --> B[cleaning.py]
    B --> C[cleaned_sales.csv]
    C --> D[analysis.py]
    C --> E[visualization.py]
    C --> F[retail_sales.db]
    D --> G[insights.json]
    E --> H[PNG and HTML Charts]
    F --> I[business_queries.sql]
```
