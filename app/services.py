from typing import Optional

class AppServices:
    """
    Хранит все тяжелые объекты, которые должны существовать 1 раз на процесс:
    - LLM
    - Embeddings
    - Reranker
    - Anything else heavy
    """
    def __init__(self):
        self.llm = None
        self.embedder = None
        self.reranker = None

services: Optional[AppServices] = None
