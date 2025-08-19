import re, argparse
from docx import Document
from docx.shared import Inches

def modify_word_document(input_file, output_file):
    """
    Modify a Word document to format multiple choice questions by:
    1. Marking correct answers with asterisks
    2. Removing metadata (Answer, Page Ref, Skill, Objective, Difficulty)
    
    Args:
        input_file (str): Path to the input Word document
    """
    
    # Load the document
    doc = Document(input_file)
    
    # Process each paragraph
    i = 0
    while i < len(doc.paragraphs):
        paragraph = doc.paragraphs[i]
        text = paragraph.text.strip()
        
        # Look for answer lines
        if text.startswith("Answer:"):
            # Check if it's a True/False question
            tf_match = re.search(r'Answer:\s*(TRUE|FALSE)', text, re.IGNORECASE)
            if tf_match:
                correct_answer = tf_match.group(1).upper()
                
                # Find the question statement
                # Look backwards to find the question
                j = i - 1
                while j >= 0:
                    question_text = doc.paragraphs[j].text.strip()
                    
                    # Check if this is a numbered question
                    if re.match(r'^\d+\)', question_text):
                        # Mark this question for True/False formatting
                        # We'll store the info and format it later
                        doc.paragraphs[j].text = f"TF_MARKER|||{question_text}|||{correct_answer}"
                        break
                    
                    j -= 1
                    
            else:
                # Extract the correct answer letter for multiple choice
                answer_match = re.search(r'Answer:\s*([A-E])', text)
                if answer_match:
                    correct_answer = answer_match.group(1)
                    
                    # Find and mark the correct answer choice
                    # Look backwards through previous paragraphs to find the question choices
                    j = i - 1
                    while j >= 0:
                        choice_text = doc.paragraphs[j].text.strip()
                        
                        # Check if this paragraph contains the correct answer choice
                        choice_pattern = rf'^{correct_answer}\)\s*(.+)'
                        match = re.match(choice_pattern, choice_text)
                        if match:
                            # Mark with asterisk
                            new_text = f"*{correct_answer}) {match.group(1)}"
                            doc.paragraphs[j].text = new_text
                            break
                        
                        # Stop looking if we hit another question (number followed by parenthesis)
                        if re.match(r'^\d+\)', choice_text):
                            break
                        
                        j -= 1
                
            # Remove the current paragraph (Answer line) and subsequent metadata
            # This applies to both multiple choice and true/false questions
            paragraphs_to_remove = []
            k = i
            
            # Collect all metadata paragraphs
            while k < len(doc.paragraphs):
                meta_text = doc.paragraphs[k].text.strip()
                
                # Check if it's a metadata line or empty line that's part of the metadata block
                if (meta_text.startswith("Answer:") or 
                    meta_text.startswith("Page Ref:") or
                    meta_text.startswith("AACSB:") or
                    meta_text.startswith("Skill:") or
                    meta_text.startswith("Objective:") or
                    meta_text.startswith("Difficulty:") or
                    meta_text == ""):
                    
                    paragraphs_to_remove.append(k)
                    k += 1
                    
                    # If we hit an empty line, check if the next line starts a new question
                    if meta_text == "" and k < len(doc.paragraphs):
                        next_text = doc.paragraphs[k].text.strip()
                        if re.match(r'^\d+\)', next_text) or next_text.startswith("TF_MARKER"):
                            break
                else:
                    # If we hit a line that doesn't match metadata pattern, stop
                    break
            
            # Remove paragraphs in reverse order to maintain indices
            for idx in reversed(paragraphs_to_remove):
                # Remove the paragraph element
                p = doc.paragraphs[idx]
                p._element.getparent().remove(p._element)
            
            # Adjust the loop counter since we removed paragraphs
            i = max(0, i - len(paragraphs_to_remove))
            continue
        
        i += 1
    
    # Second pass: Format True/False questions and add spacing
    i = 0
    while i < len(doc.paragraphs):
        paragraph = doc.paragraphs[i]
        text = paragraph.text.strip()
        
        # Add blank line before numbered questions
        if re.match(r'^\d+\)', text):
            # Check if the previous paragraph is not empty
            if i > 0 and doc.paragraphs[i-1].text.strip() != "":
                # Insert a blank paragraph before this question
                blank_para = doc.add_paragraph("")
                current_element = paragraph._element
                parent = current_element.getparent()
                parent.insert(list(parent).index(current_element), blank_para._element)
                i += 1  # Adjust index since we added a paragraph
        
        # Handle TF_MARKER formatting
        elif text.startswith("TF_MARKER|||"):
            # Extract the stored information
            parts = text.split("|||")
            if len(parts) == 3:
                question_text = parts[1]
                correct_answer = parts[2]
                
                # Check if we need a blank line before TF
                if i > 0 and doc.paragraphs[i-1].text.strip() != "":
                    # Insert a blank paragraph before TF
                    blank_para = doc.add_paragraph("")
                    current_element = paragraph._element
                    parent = current_element.getparent()
                    parent.insert(list(parent).index(current_element), blank_para._element)
                    i += 1  # Adjust index
                
                # Replace current paragraph with "TF"
                paragraph.text = "TF"
                
                # Add the question as the next paragraph
                question_para = doc.add_paragraph(question_text)
                # Insert after current paragraph
                current_element = paragraph._element
                parent = current_element.getparent()
                parent.insert(list(parent).index(current_element) + 1, question_para._element)
                
                # Add the answer as the paragraph after that
                answer_para = doc.add_paragraph(correct_answer)
                parent.insert(list(parent).index(current_element) + 2, answer_para._element)
        
        i += 1
    
    # Save the modified document
    doc.save(output_file)
    print(f"Document successfully modified and saved as: {output_file}")


def main():
    """
    Main function to run the document modification
    """
    
    parser = argparse.ArgumentParser(
        description="Detect and profile operating systems from network traffic",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  python input_questions.docx
        """
    )

    parser.add_argument("input_questions", help="Path to the pcap file to analyze")

    args = parser.parse_args()

    # Check if file exists
    import os
    if not os.path.exists(args.input_questions):
        print(f"Error: File '{args.input_questions}' not found.")
        sys.exit(1)
        
        
    # File paths - modify these as needed
    input_file = args.input_questions  # Change to your input file path
    output_file = args.input_questions+"_modified_questions.docx"  # Change to desired output file path
    
    try:
        modify_word_document(input_file, output_file)
        print("Processing completed successfully!")
        
    except FileNotFoundError:
        print(f"Error: Could not find the input file '{input_file}'")
        print("Please make sure the file exists and the path is correct.")
        
    except Exception as e:
        print(f"An error occurred: {str(e)}")
        print("Please check your input file and try again.")

if __name__ == "__main__":
    main()
