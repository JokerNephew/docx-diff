from word_diff_tool import create_compare_word_documents_tool


def build_word_diff_tools(model):
    """Pass the returned list to create_deep_agent(..., tools=...)."""
    return [
        create_compare_word_documents_tool(
            model=model,
            renderer="auto",
            render_dpi=160,
        )
    ]
