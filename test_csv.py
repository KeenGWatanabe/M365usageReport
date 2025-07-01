import pandas as pd
import os

print("📂 Current working directory:", os.getcwd())

df = pd.DataFrame([{"name": "Roger", "status": "Testing CSV write"}])
file_path = os.path.join(os.getcwd(), "test_output.csv")

try:
    df.to_csv(file_path, index=False)
    print(f"✅ Successfully saved CSV to: {file_path}")
except Exception as e:
    print("❌ Failed to write CSV:", e)

# Check if file actually exists
print("📄 File exists after write:", os.path.exists(file_path))
