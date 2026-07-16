
---

## 🛠️ Data Cleaning Process

The raw data had several issues that were resolved:

| Issue | Solution |
|-------|----------|
| Multiple gender formats (`f`, `FEMALE`, `M`, `male`) | Standardized to `Male` / `Female` |
| Mixed currency formats (`USD 100`, `$40`, `40`) | Converted to numeric values |
| Inconsistent active status (`TRUE`, `yes`, `Y`, `1`) | Standardized to `ACTIVE` / `INACTIVE` |
| Missing ages | Filled with median age |
| Missing experience | Filled with 0 (Beginner) |
| Satisfaction percentages | Converted to decimal values |

### Excel Formulas Used:
```excel
# Gender Standardization
=IF(LEFT(LOWER(C2),1)="m","Male",IF(LEFT(LOWER(C2),1)="f","Female","Unknown"))

# Rate Cleaning
=IFERROR(VALUE(SUBSTITUTE(SUBSTITUTE(H2,"USD ",""),"$","")),0)

# Active Status
=IF(OR(K2=1,K2="TRUE",K2="yes",K2="Y"),"ACTIVE",IF(OR(K2=0,K2="FALSE",K2="no",K2="N"),"INACTIVE","INACTIVE"))

# Experience Categorization
=IF(J2<5,"Beginner",IF(J2<10,"Intermediate",IF(J2<20,"Experienced","Expert")))
