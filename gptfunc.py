import json
import os

from langchain import PromptTemplate
from langchain.chains.summarize import load_summarize_chain
from langchain.chat_models import ChatOpenAI,AzureChatOpenAI
from langchain.docstore.document import Document
from langchain.prompts import PromptTemplate
from langchain.text_splitter import CharacterTextSplitter

from dotenv import load_dotenv

load_dotenv()

AZURE_BASE_URL = os.environ.get("AZURE_BASE_URL")
AZURE_API_KEY = os.environ.get("AZURE_API_KEY")
AZURE_DEPLOYMENT_NAME = os.environ.get("AZURE_DEPLOYMENT_NAME")

# read config from config.json
# with open("config.json", "r") as f:
#     config = json.load(f)

# # get openai api key from config.json
# api_key = config["openai_api_key"]

# os.environ["OPENAI_API_KEY"] = api_key

# use azure model
llm = AzureChatOpenAI(
    openai_api_base=AZURE_BASE_URL,
    openai_api_version="2023-07-01-preview",
    deployment_name=AZURE_DEPLOYMENT_NAME,
    openai_api_key=AZURE_API_KEY,
    openai_api_type = "azure",
)



def gpt_summarize(text, model_name="gpt-3.5-turbo"):

    text_splitter = CharacterTextSplitter(chunk_size=2000, chunk_overlap=0)
    texts = text_splitter.split_text(text)

    docs = [Document(page_content=t) for t in texts]

    # llm = ChatOpenAI(model_name=model_name)

    prompt_template = """Write a concise summary of the following:

    {text}

    CONCISE SUMMARY IN CHINESE:"""
    PROMPT = PromptTemplate(template=prompt_template, input_variables=["text"])

    # chain = load_summarize_chain(llm, chain_type="stuff", prompt=PROMPT)

    # response = chain.run(docs)

    chain = load_summarize_chain(llm, chain_type="map_reduce", return_intermediate_steps=True, map_prompt=PROMPT, combine_prompt=PROMPT)
    response = chain({"input_documents": docs}, return_only_outputs=True)
    output=response['output_text']
    return output
