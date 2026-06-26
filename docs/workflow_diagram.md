# Workflow Diagram

```mermaid
flowchart TD
    A[Generate / Collect Data] --> B[Profile Data Quality]
    B --> C[Clean Missing Values, Duplicates, Types]
    C --> D[Remove Outliers]
    D --> E[Engineer Features]
    E --> F[EDA and SQL Analysis]
    F --> G[Dashboard Design]
    G --> H[Business Insights]
    H --> I[Portfolio README and Resume Assets]
```
