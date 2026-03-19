import os
from openai import APIError, AuthenticationError, OpenAI, RateLimitError
import docx
import pandas as pd
from dotenv import load_dotenv

class CommentsSummarizer:
    def __init__(self, api_key):
        # Load environment variables from .env file
        load_dotenv()
        api_key = os.getenv("OPENAI_API_KEY")
        
        if not api_key:
            raise ValueError("API key is required. Please set it in the .env file.")
        self.client = OpenAI(api_key=api_key)
        
    def load_comments_from_word(self, word_file):
        """Load comments from a Word document."""
        doc = docx.Document(word_file)
        return [para.text for para in doc.paragraphs if para.text.strip()]
    
    def load_comments_from_excel(self, excel_file):
        """Load comments from an Excel file."""
        df = pd.read_excel(excel_file)
        return df['Comments'].dropna().tolist()  # Assuming comments are in a column named 'Comments'
    
    def summarize_comments(self, comments):
        """Send comments to OpenAI API for summarization."""
        joined_comments = "\n".join(comments)
        
        try:
            response = self.client.chat.completions.create(
                model = "gpt-3.5-turbo",
                messages=[
                    {"role": "system", "content": ("You are an evaluation expert. Summarize extracted comments "
                            "according to the OECD DAC criteria: Relevance, Coherence, "
                            "Effectiveness, Efficiency, Impact, and Sustainability. "
                            "Highlight main themes, recurring issues, and illustrative points "
                            "under each criterion.")},
                    {
                        "role": "user", "content": f"Here are the extrated comments:\n{joined_comments}\n\nPlease provide a concise summary of these comments. Please provide a structured summary that categorizes the comments under the OECD DAC criteria: Relevance, Coherence, Effectiveness, Efficiency, Impact, and Sustainability. Highlight main themes, recurring issues, and illustrative points under each criterion."
                        }
                ],
                max_tokens=800
            )
            return "\n\n\n" + response["choices"][0]["message"]["content"].strip() + "\n\n\n"
        
        except AuthenticationError:
            return (
                "\n\n\n ⚠️ Authentication failed. Please check your OpenAI API key and ensure it is correctly set in the .env file.\n\n\n"
            )
        
        except RateLimitError:
            return (
                "\n\n\n ⚠️ You’ve exceeded your current OpenAI quota. "
            "Please check your plan and billing details at https://platform.openai.com/account/billing "
            "before running the summarizer again.\n\n\n"
            )
            
        except APIError as e:
            return f"\n\n\n ⚠️ An error occurred while communicating with the OpenAI API: {str(e)}\n\n\n"