import re
from difflib import SequenceMatcher


def _normalize_text(text: str) -> str:
    return re.sub(r"\s+", " ", text or "").strip()


def build_rag_chunks(parsed_data: dict) -> list:
    chunks = []

    metadata = parsed_data.get("metadata", {})
    if metadata:
        chunks.append({
            "source": "Document Metadata",
            "text": _normalize_text(" ".join([f"{k}: {v}" for k, v in metadata.items() if v]))
        })

    header_fields = parsed_data.get("header_fields", {})
    for key, value in header_fields.items():
        if value:
            chunks.append({
                "source": f"Header Field: {key}",
                "text": _normalize_text(f"{key}: {value}")
            })

    for heading, paragraphs in parsed_data.get("sections", {}).items():
        section_text = _normalize_text(" ".join(paragraphs))
        if section_text:
            chunks.append({
                "source": f"Section: {heading}",
                "text": section_text
            })

    for table_idx, table in enumerate(parsed_data.get("tables", []), start=1):
        for row_idx, row in enumerate(table.get("rows", []), start=1):
            row_text = _normalize_text(" ".join([cell.get("text", "") for cell in row if not cell.get("merged")]))
            if row_text:
                chunks.append({
                    "source": f"Table {table_idx} Row {row_idx}",
                    "text": row_text
                })

    for comment in parsed_data.get("comments", []):
        author = comment.get("author", "Unknown")
        text = comment.get("text", "")
        if text:
            chunks.append({
                "source": f"Comment by {author}",
                "text": _normalize_text(text)
            })

    if not chunks:
        chunks.append({
            "source": "Document",
            "text": _normalize_text(" ".join(parsed_data.get("paragraphs", [])))
        })

    return chunks


def _keyword_score(question: str, chunk_text: str) -> float:
    question_tokens = set(re.findall(r"\w+", question.lower()))
    chunk_tokens = set(re.findall(r"\w+", chunk_text.lower()))
    overlap = len(question_tokens.intersection(chunk_tokens))
    return overlap


def _similarity_score(question: str, chunk_text: str) -> float:
    return SequenceMatcher(None, question.lower(), chunk_text.lower()).ratio()


def retrieve_top_chunks(question: str, chunks: list, top_n: int = 3) -> list:
    scored = []
    normalized_question = _normalize_text(question)

    for chunk in chunks:
        chunk_text = chunk.get("text", "")
        if not chunk_text:
            continue

        score = _keyword_score(normalized_question, chunk_text) * 2
        score += _similarity_score(normalized_question, chunk_text)

        scored.append((score, chunk))

    scored.sort(key=lambda item: item[0], reverse=True)
    top_chunks = [item[1] for item in scored if item[0] > 0][:top_n]

    if not top_chunks and chunks:
        top_chunks = chunks[:top_n]

    return top_chunks


def build_rag_summary(parsed_data: dict, top_n: int = 3) -> str:
    chunks = build_rag_chunks(parsed_data)
    top_chunks = retrieve_top_chunks("summary", chunks, top_n=top_n)
    if not top_chunks:
        return "No summary available."

    summary_lines = [f"{chunk['source']}: {chunk['text']}" for chunk in top_chunks]
    return " \n".join(summary_lines)


def _compose_answer(question: str, chunks: list) -> str:
    if not chunks:
        return "I could not find relevant content in the document."

    section_names = ", ".join([chunk["source"] for chunk in chunks])
    context_text = " ".join([chunk["text"] for chunk in chunks])

    return (
        f"Based on the document content from {section_names}, the most relevant information is: {context_text}"
    )


def answer_question(question: str, parsed_data: dict, top_n: int = 3) -> dict:
    chunks = build_rag_chunks(parsed_data)
    top_chunks = retrieve_top_chunks(question, chunks, top_n=top_n)

    return {
        "question": question,
        "answer": _compose_answer(question, top_chunks),
        "relevant_context": top_chunks
    }
