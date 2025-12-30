import gradio as gr

def greet(name):
    return f"Chào {name} từ Hugging Face!"

demo = gr.Interface(fn=greet, inputs="text", outputs="text")
demo.launch()