import streamlit as st
import os
from anthropic import Anthropic
from dotenv import load_dotenv

# Load environment variables
load_dotenv()

# Page configuration
st.set_page_config(
    page_title="Medical Information Request Draft Generator",
    page_icon="🏥",
    layout="wide"
)

# Initialize Anthropic client
@st.cache_resource
def get_anthropic_client():
    api_key = os.getenv("ANTHROPIC_API_KEY")
    if not api_key:
        st.error("⚠️ ANTHROPIC_API_KEY not found in environment variables. Please set it in your .env file.")
        st.stop()
    return Anthropic(api_key=api_key)

# Main title
st.title("🏥 Medical Information Request Draft Generator")
st.markdown("---")
st.markdown("Help medical affairs teams draft professional responses to HCP questions")

# Sidebar for instructions
with st.sidebar:
    st.header("Instructions")
    st.markdown("""
    1. Enter the HCP question in the text area
    2. Optionally specify the drug/product name
    3. Click 'Generate Response' to create a draft
    4. Review and refine the generated response
    """)

# Input fields
col1, col2 = st.columns([2, 1])

with col1:
    hcp_question = st.text_area(
        "HCP Question",
        height=150,
        placeholder="Enter the healthcare professional's question here...",
        help="The question or request from the healthcare professional"
    )

with col2:
    drug_name = st.text_input(
        "Drug/Product Name (Optional)",
        placeholder="e.g., Product X",
        help="Optional: Specify the drug or product name if relevant"
    )

# Generate button
generate_button = st.button("Generate Response", type="primary", use_container_width=True)

# Response display area
if generate_button:
    if not hcp_question.strip():
        st.warning("⚠️ Please enter an HCP question before generating a response.")
    else:
        with st.spinner("Generating professional response..."):
            try:
                client = get_anthropic_client()
                
                # Build the prompt
                prompt = f"""You are a medical affairs professional drafting a response to a healthcare professional's question. 

Your response must be professional, accurate, evidence-based, and compliant with medical information standards.

HCP Question: {hcp_question}
"""
                
                if drug_name.strip():
                    prompt += f"Drug/Product Name: {drug_name}\n"
                
                prompt += """
Please structure your response with the following sections:

1. Professional Greeting: A courteous opening addressing the healthcare professional
2. Response Body: A clear, comprehensive answer to the question, written in professional medical communication tone
3. Key Points: Bullet points summarizing the most important information
4. References Placeholder: A note indicating where references will be added
5. Sign-off: A professional closing with appropriate contact information placeholder

Ensure the tone is:
- Professional and respectful
- Clear and concise
- Evidence-based in approach
- Compliant with medical information standards
- Appropriate for communication with healthcare professionals

Generate the complete response now:"""

                # Call Claude API
                message = client.messages.create(
                    model="claude-sonnet-4-20250514",
                    max_tokens=2000,
                    messages=[
                        {
                            "role": "user",
                            "content": prompt
                        }
                    ]
                )
                
                # Extract response
                response_text = message.content[0].text
                
                # Display the response
                st.markdown("---")
                st.subheader("Generated Response")
                st.markdown(response_text)
                
                # Download button
                st.download_button(
                    label="Download Response",
                    data=response_text,
                    file_name="medical_response_draft.txt",
                    mime="text/plain"
                )
                
            except Exception as e:
                st.error(f"❌ Error generating response: {str(e)}")
                st.info("Please check your API key and try again.")

# Footer
st.markdown("---")
st.markdown(
    "<div style='text-align: center; color: #666;'>Medical Information Request Draft Generator</div>",
    unsafe_allow_html=True
)
