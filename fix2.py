path = r"c:\Users\aksha\OneDrive\Desktop\DA2\app.py"
with open(path, encoding="utf-8") as f:
    lines = f.readlines()

fixed = []
for line in lines:
    # If line has width='stretch', theme=None) but is NOT a plotly_chart line -> revert
    if "width='stretch', theme=None)" in line and "st.plotly_chart" not in line:
        line = line.replace(", width='stretch', theme=None)", ", use_container_width=True)")
    fixed.append(line)

with open(path, "w", encoding="utf-8") as f:
    f.writelines(fixed)

# Report
plotly_ok  = sum(1 for l in fixed if "st.plotly_chart" in l and "theme=None" in l)
bad_button = sum(1 for l in fixed if "theme=None" in l and "st.plotly_chart" not in l and "theme=None" in l)
print(f"plotly_chart with theme=None : {plotly_ok}")
print(f"Non-plotly lines with theme=None : {bad_button}")
print("Done.")
