# Analytics Flowchart

```mermaid
flowchart TD
    A[Start] --> B{Raw data available?}
    B -- No --> C[Generate synthetic data]
    B -- Yes --> D[Load source data]
    C --> E[Clean and validate]
    D --> E
    E --> F[Analyze KPIs]
    F --> G[Create SQL layer]
    G --> H[Build dashboards]
    H --> I[Generate recommendations]
    I --> J[End]
```
