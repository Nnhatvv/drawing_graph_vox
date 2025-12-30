import gradio as gr

# def greet(name):
#     return f"Chào {name} từ Hugging Face!"

# demo = gr.Interface(fn=greet, inputs="text", outputs="text")
# demo.launch()

# 2. Định nghĩa hàm xử lý logic
def greet(name, intensity):
    return "Chào " + name + "!" * int(intensity)

# 3. Thiết lập giao diện
demo = gr.Interface(
    fn=greet, 
    inputs=["text", gr.Slider(value=2, minimum=1, maximum=10, step=1)],
    outputs="text",
    title="Giao diện ví dụ trên Colab"
)

# 4. Chạy giao diện
demo.launch()