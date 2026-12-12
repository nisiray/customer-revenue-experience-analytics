# ==========================================
# Company X Audience Data Pre-processing
# Input:  Company_X_Audience.xlsx
# Output: Company_X_Audience_Cleaned.xlsx
# ==========================================

# Install packages once if needed:
# install.packages(c("tidyverse", "readxl", "lubridate", "writexl"))

library(tidyverse)
library(readxl)
library(lubridate)
library(writexl)

# 1. Load Excel dataset
raw_data <- read_excel(
  path = "Company_X_Audience.xlsx",
  sheet = "AudienceData"
)

# 2. Clean column names
data <- raw_data %>%
  rename_with(~ str_replace_all(.x, " ", "_")) %>%
  rename_with(~ str_replace_all(.x, "-", "_")) %>%
  rename_with(str_to_lower)

# 3. Convert customer_id to character before duplicate checking
data <- data %>%
  mutate(
    customer_id = as.character(customer_id)
  )

# 4. Check duplicate customer IDs
duplicate_customer_ids <- data %>%
  filter(duplicated(customer_id) | duplicated(customer_id, fromLast = TRUE)) %>%
  arrange(customer_id)

print("Duplicate Customer IDs found:")
print(duplicate_customer_ids)

duplicate_id_count <- data %>%
  count(customer_id) %>%
  filter(n > 1)

print("Duplicate Customer ID count:")
print(duplicate_id_count)

# 5. Remove duplicate customers based on customer_id
rows_before <- nrow(data)

data <- data %>%
  distinct(customer_id, .keep_all = TRUE)

rows_after <- nrow(data)

duplicates_removed <- rows_before - rows_after

print("Number of duplicate customer records removed:")
print(duplicates_removed)

# 6. Convert data types and recode Repeat Visit
data <- data %>%
  mutate(
    age = as.numeric(age),
    gender = as.factor(gender),
    country = as.factor(country),
    visit_date = as.Date(visit_date),
    seating_region = as.factor(seating_region),
    ticket_price = as.numeric(ticket_price),
    num_tickets = as.numeric(num_tickets),
    merchandise_spend = as.numeric(merchandise_spend),
    drink_spend = as.numeric(drink_spend),
    satisfaction_score = as.numeric(satisfaction_score),
    recommendation_likelihood = as.numeric(recommendation_likelihood),
    
    # Convert Repeat Visit:
    # 1 = Yes
    # 0 = No
    repeat_visit = case_when(
      as.character(repeat_visit) == "1" ~ "Yes",
      as.character(repeat_visit) == "0" ~ "No",
      str_to_lower(as.character(repeat_visit)) == "yes" ~ "Yes",
      str_to_lower(as.character(repeat_visit)) == "no" ~ "No",
      TRUE ~ NA_character_
    ),
    
    repeat_visit = as.factor(repeat_visit)
  )

# 7. Check missing values before cleaning
missing_before <- data %>%
  summarise(across(everything(), ~ sum(is.na(.))))

print("Missing values before cleaning:")
print(missing_before)

# 8. Function to calculate mode for categorical columns
get_mode <- function(x) {
  x <- x[!is.na(x)]
  
  if (length(x) == 0) {
    return(NA_character_)
  }
  
  names(sort(table(x), decreasing = TRUE))[1]
}

# 9. Define numeric and categorical columns
numeric_columns <- c(
  "age",
  "ticket_price",
  "num_tickets",
  "merchandise_spend",
  "drink_spend",
  "satisfaction_score",
  "recommendation_likelihood"
)

categorical_columns <- c(
  "gender",
  "country",
  "seating_region",
  "repeat_visit"
)

# 10. Replace missing numeric values with median
data <- data %>%
  mutate(
    across(
      all_of(numeric_columns),
      ~ ifelse(is.na(.x), median(.x, na.rm = TRUE), .x)
    )
  )

# 11. Replace missing categorical values with mode
data <- data %>%
  mutate(
    across(
      all_of(categorical_columns),
      ~ ifelse(is.na(.x), get_mode(.x), as.character(.x))
    )
  ) %>%
  mutate(
    across(all_of(categorical_columns), as.factor)
  )

# 12. Check age range
age_range <- data.frame(
  minimum_age = min(data$age, na.rm = TRUE),
  maximum_age = max(data$age, na.rm = TRUE)
)

print("Age range:")
print(age_range)

# 13. Create age categories
data <- data %>%
  mutate(
    age_category = case_when(
      age >= 18 & age <= 29 ~ "Young Adult",
      age >= 30 & age <= 39 ~ "Adult",
      age >= 40 & age <= 59 ~ "Middle-Aged Adult",
      age >= 60 ~ "Senior Adult",
      TRUE ~ "Unknown"
    ),
    age_category = factor(
      age_category,
      levels = c(
        "Young Adult",
        "Adult",
        "Middle-Aged Adult",
        "Senior Adult",
        "Unknown"
      )
    )
  )

# 14. Outlier detection report using IQR method
outlier_check_columns <- c(
  "age",
  "ticket_price",
  "num_tickets",
  "merchandise_spend",
  "drink_spend",
  "satisfaction_score",
  "recommendation_likelihood"
)

outlier_report <- data.frame()

for (col in outlier_check_columns) {
  
  x <- data[[col]]
  
  q1 <- quantile(x, 0.25, na.rm = TRUE)
  q3 <- quantile(x, 0.75, na.rm = TRUE)
  iqr_value <- IQR(x, na.rm = TRUE)
  
  lower_limit <- q1 - 1.5 * iqr_value
  upper_limit <- q3 + 1.5 * iqr_value
  
  outlier_values <- x[x < lower_limit | x > upper_limit]
  
  temp_report <- data.frame(
    column_name = col,
    lower_limit = lower_limit,
    upper_limit = upper_limit,
    number_of_outliers = length(outlier_values),
    outlier_values = paste(outlier_values, collapse = ", ")
  )
  
  outlier_report <- rbind(outlier_report, temp_report)
}

print("Outlier Report Before Capping:")
print(outlier_report)

# 15. Calculate 95th percentile cap values for spending variables
merchandise_cap <- quantile(data$merchandise_spend, 0.95, na.rm = TRUE)
drink_cap <- quantile(data$drink_spend, 0.95, na.rm = TRUE)

cap_values <- data.frame(
  variable = c("merchandise_spend", "drink_spend"),
  cap_method = c("95th percentile", "95th percentile"),
  upper_cap_value = c(merchandise_cap, drink_cap)
)

print("95th Percentile Cap Values:")
print(cap_values)

# 16. Cap spending outliers at 95th percentile
# Note: satisfaction_score is kept unchanged because low satisfaction values are valid.
data_cleaned <- data %>%
  mutate(
    merchandise_spend = ifelse(
      merchandise_spend > merchandise_cap,
      merchandise_cap,
      merchandise_spend
    ),
    
    drink_spend = ifelse(
      drink_spend > drink_cap,
      drink_cap,
      drink_spend
    )
  )

# 17. Count how many values were capped
values_capped_report <- data.frame(
  variable = c("merchandise_spend", "drink_spend"),
  values_capped = c(
    sum(data$merchandise_spend > merchandise_cap, na.rm = TRUE),
    sum(data$drink_spend > drink_cap, na.rm = TRUE)
  ),
  cap_value = c(merchandise_cap, drink_cap)
)

print("Values Capped Report:")
print(values_capped_report)

# 18. Check missing values after cleaning
missing_after <- data_cleaned %>%
  summarise(across(everything(), ~ sum(is.na(.))))

print("Missing values after cleaning:")
print(missing_after)

# 19. Final preview
print("Cleaned data preview:")
print(head(data_cleaned))

glimpse(data_cleaned)
summary(data_cleaned)

# 20. Save cleaned dataset as Excel file
write_xlsx(
  data_cleaned,
  path = "Company_X_Audience_Cleaned.xlsx"
)

print("Pre-processing complete. Cleaned Excel file saved as Company_X_Audience_Cleaned.xlsx")





