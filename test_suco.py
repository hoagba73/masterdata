import os
import sys

# Thêm đường dẫn gốc để import
sys.path.append(os.path.dirname(os.path.abspath(__file__)))

from tool_suco.suco_builder import process_suco_file

input_file = "d:/Career/I_Love_Data-main/I_Love_Data-main/tool_suco/Template sum sự cố_NBF_đội MC_v1  input.xlsx"
template_file = "d:/Career/I_Love_Data-main/I_Love_Data-main/tool_suco/Template  Sự Cố output.xlsx"
output_file = "d:/Career/I_Love_Data-main/I_Love_Data-main/tool_suco/Test_Output.xlsx"

total = process_suco_file(input_file, template_file, output_file, 1000, "NBF_2R")
print(f"Total processed: {total}")
