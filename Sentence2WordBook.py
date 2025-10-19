"""
Author: srjoy5000
Using googletrans==3.1.0a0 instead of 4.0.0-rc1 to avoid errors

Directory Structure
- main.py -> for execution
- S2WB.py
- GUI.py
- data.JSON
- wordbook.xlsx
"""


import spacy
import json
import os
import pandas as pd
from googletrans import Translator
from datetime import datetime

JSON_PATH = "data.json"
PROMPT_PATH = "Multilingual_Translation_Prompt.txt"
EXCEL_PATH = "wordbook.xlsx"
target_languages = {
    'en': 'ENGLISH',
    'fr': 'FRENCH',
    'pt': 'PORTUGUESE',
    'ja': 'JAPANESE',
}
target_POS = {
    "NOUN": "nouns",
    "VERB": "verbs",
    "ADJ": "adjectives",
    "ADV": "adverbs",
    # "AUX": "auxiliary" # not recommended
}
print_output = False
create_prompt = {
    "nouns": False,
    "verbs": False,
    "adjectives": False,
    "adverbs": False,
}

MODELS = {
    'en': 'en_core_web_sm',
    'fr': 'fr_core_news_sm',
    'pt': 'pt_core_news_sm',
    'ja': 'ja_core_news_sm',
}
# MODELS = {
#     'en': 'en_core_web_md',
#     'fr': 'fr_core_news_md',
#     'pt': 'pt_core_news_md',
#     'ja': 'ja_core_news_md',
# }
# Create an instance of the Translator
translator = Translator()

# input_string = "Bonjour, comment ça va?"
# input_string = "J’ai vu un chien courir dans le parc."
# input_string = "Sucessor espiritual de Ghost of Tsushima está com grande desconto ao usar Cupom exclusivo"
input_string = "Os preços e ofertas mencionados são válidos no momento da publicação e podem mudar sem aviso prévio."
# input_string = "This is the first film. Here is another one!"
# input_string = "This is the first movie. There will be another one!"
# input_string = "Ela está cansada e quer dormir."


def load_data(file_path=JSON_PATH):
    if os.path.exists(file_path):
        with open(file_path, "r", encoding="utf-8") as f:
            return json.load(f)
    else:
        return {pos_name: [] for pos_name in target_POS.values()}
        # return {"nouns": [], "verbs": [], "adjectives": [], "adverbs": []}


def save_data(file_path=JSON_PATH, data=None):
    with open(file_path, "w", encoding="utf-8") as f:
        json.dump(data, f, indent=4, ensure_ascii=False)


def read_prompt(prompt=PROMPT_PATH):
    try:
        with open(prompt, "r") as file:
            file_content = file.read()
            return file_content
    except FileNotFoundError:
        print(f"Error: The file '{prompt}' was not found.")


def export_table(file_path=JSON_PATH, pos_list=target_POS.values()):
    data = load_data(file_path)
    df_obj = {}
    with pd.ExcelWriter(EXCEL_PATH, engine='xlsxwriter') as writer:
        for pos in pos_list:
            df = pd.json_normalize(data[pos], sep="_")
            if not df.empty:
                df = df[
                    [
                        'translations_en', 'translations_fr', 'translations_ja', 'translations_pt',
                        'examples_en', 'examples_fr', 'examples_ja', 'examples_pt',
                        'source_sentence', 'created_at', 'notes'
                    ]
                ]
                df_obj[pos] = df
                if print_output:
                    print(
                        f"{"="*150}\nPOS: {pos.upper()}\n{df}\n{"="*150}")
                if create_prompt[pos]:
                    df_translations = df[[
                        'translations_en', 'translations_fr', 'translations_ja', 'translations_pt']]
                    print(
                        "Copy and paste the following prompt to your choice of AI Chatbot!")
                    print(
                        f"{"*"*150}\n{read_prompt().replace("{pos}", pos).replace("{target_languages.values()}", ", ".join(target_languages.values()))}\n\nINPUT:\n{df_translations.to_string()}\n{"*"*150}")
                df.to_excel(writer, sheet_name=f"{pos}_wordbook", index=True)
    print("✅ Saved an excel file!")
    return df_obj


def generate_translations_and_examples(pos_name, lemma, detected_lang, target_langs):  # <-
    # translations = {
    #     "en": ["dog"],
    #     "fr": ["chien"],
    #     "ja": ["犬"],
    #     "pt": ["cachorro"]
    # }
    translations = {
        k:
        lemma if k == detected_lang
        else translator.translate(f"{lemma} ({pos_name})", src=detected_lang, dest=k).text or "" for k in target_langs
    }
    print(f"🟢 Registering {pos_name.upper()}: {translations}")
    # examples = {
    #     "en": "The dog barks.",
    #     "fr": "Le chien aboie.",
    #     "ja": "その犬は吠える。",
    #     "pt": "O cachorro late."
    # }
    examples = {
        "en": "",
        "fr": "",
        "ja": "",
        "pt": ""
    }
    return translations, examples


def process_text(input_text, target_langs=target_languages.keys()):
    print(f"{"="*150}\n⏳ Processing your input text!")
    detected_lang = translator.detect(input_text).lang
    nlp = spacy.load(MODELS[detected_lang])

    if not nlp:
        print(f"No spaCy model for language: {detected_lang}")
        return

    print(
        f"🔍 Detected language input: {target_languages[detected_lang]}")

    data = load_data()
    doc = nlp(input_text)
    # new_entries = {"nouns": [], "verbs": [], "adjectives": [], "adverbs": []}
    new_entries = {pos_name: [] for pos_name in target_POS.values()}

    print("⏳ Generating translations")
    for token in doc:
        if token.pos_ in target_POS.keys():
            pos_name = target_POS[token.pos_]
            lemma = token.lemma_.lower()

            # 重複チェック
            if pos_name in data.keys() and any(lemma in item["translations"].get(detected_lang, []) for item in data[pos_name]):
                print(
                    f"🟡 '{lemma}' ({detected_lang}) already exists in {pos_name}. Registration skipped."
                )
                continue

            # 翻訳と例文を作成
            translations, examples = generate_translations_and_examples(pos_name,
                                                                        lemma, detected_lang, target_langs)

            entry = {
                "translations": translations,
                "examples": examples or {},
                "source_sentence": token.sent.text or "",
                "created_at": datetime.now().isoformat(timespec='seconds'),
                "notes": ""
            }
            new_entries[pos_name].append(entry)

    if any(new_entries.values()):
        for pos_name, words in new_entries.items():
            if pos_name in data.keys():
                data[pos_name].extend(words)
            else:
                data[pos_name] = words

        save_data(data=data)
        export_table()
        print("✅ Registration completed!")
    else:
        if any(create_prompt.values()):
            export_table()
        print("☑️  No new word was found... Registration skipped...")
    print(f"{"="*150}")


process_text(input_string)
