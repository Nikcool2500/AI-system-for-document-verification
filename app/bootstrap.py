from llama_cpp import Llama
import torch
from sentence_transformers import SentenceTransformer
from app.llm_lock import llm_lock

from app.storage import BASE


print("=== BOOTSTRAP: loading models ===")

# ---------------- LLM ----------------

# Путь к скачанному GGUF-файлу модели
MODEL_PATH = BASE / "TheBloke\mistral-7b-instruct-v0.2.Q5_K_M.gguf"


def load_gguf_model(model_path):
    """
    Загружает GGUF модель.
    n_gpu_layers=-1 загружает все слои на GPU для максимальной скорости.
    n_ctx=32768 устанавливает размер контекста (можно уменьшить для экономии памяти).
    """
    model_path = str(model_path)
    print(f"Loading model {model_path}...")
    llm = Llama(
        model_path=model_path,
        n_threads=6,
        n_threads_batch=6,
        n_gpu_layers=-1,
        n_ctx=32768,
        n_batch=512,
        offload_kqv=True,
        verbose=False
    )
    return llm


def generate(llm, prompt, max_tokens=32768, top_p=0.9, top_k=1):
    """Генерация ответа с помощью GGUF модели."""
    print("Генерация ответа...")
    
    # Форматируем промпт в формат инструктивной модели Mistral
    formatted_prompt = f"[INST] {prompt} [/INST]"

    with llm_lock:
        output = llm(
            formatted_prompt,
            max_tokens=max_tokens,
            temperature=0.0,
            top_p=top_p,
            top_k=top_k,
            repeat_penalty=1.05,
            presence_penalty=0.0,
            frequency_penalty=0.0,
            seed=4242,
            echo=False,
            stream=False
        )
    
    return output['choices'][0]['text']


print(f"CUDA доступна: {torch.cuda.is_available()}")
if torch.cuda.is_available():
    print(f"Устройство: {torch.cuda.get_device_name(0)}")
    print(f"VRAM: {torch.cuda.get_device_properties(0).total_memory / 1e9:.2f} GB")

llm = load_gguf_model(MODEL_PATH)
print("LLM loaded")
print("Warming up LLM...")
try:
    print(generate(llm, 'Скажи привет', max_tokens=5))
    print("Warm up complete")
except Exception as e:
    print(e)

# ---------------- EMBEDDINGS ----------------

MODEL_NAME_EMBED = "ai-forever/ru-en-RoSBERTa"

def load_sentence_transformer(model_name=MODEL_NAME_EMBED):
    local_path = BASE / model_name
    if local_path.exists():
        print(f"LOG: Loading from local: {model_name}")
        model = SentenceTransformer(str(local_path.absolute()))
    else:
        print(f"LOG: Downloading from HuggingFace: {model_name}")
        model = SentenceTransformer(model_name)
        print(f"LOG: Saving locally to: {model_name}")
        model.save(str(local_path.absolute()))
    
    return model


sentence_transformer = load_sentence_transformer(MODEL_NAME_EMBED)
print("Embeddings loaded")


print("=== BOOTSTRAP COMPLETE ===")
