from word_diff_tool import compare_word_documents


result = compare_word_documents(
    "left.docx",
    "right.docx",
    output_dir="word_diff_output/example",
)

print(result["resultPath"])
print(result["summary"])
