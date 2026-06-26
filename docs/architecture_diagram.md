# Architecture Diagram

```mermaid
flowchart LR
    A[Raw Synthetic Retail CSV] --> B[Python Cleaning Pipeline]
    B --> C[Cleaned CSV]
    C --> D[SQLite Database]
    C --> E[EDA Notebooks]
    C --> F[Python Visualizations]
    C --> G[Excel Dashboard]
    C --> H[Power BI Model]
    D --> I[Business SQL Queries]
    F --> J[Insights and Recommendations]
    G --> J
    H --> J
```
