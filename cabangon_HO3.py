
import tkinter as tk


def add():
    num1 = int(entry1.get())
    num2 = int(entry2.get())
    answer.config(text=f"The sum of {num1} + {num2} is {num1 + num2}.")

def subtract():
    num1 = int(entry1.get())
    num2 = int(entry2.get())
    answer.config(text=f"The difference of {num1} - {num2} is {num1 - num2}.")

def multiply():
    num1 = int(entry1.get())
    num2 = int(entry2.get())
    answer.config(text=f"The product of {num1} × {num2} is {num1 * num2}.")

def divide():
    num1 = int(entry1.get())
    num2 = int(entry2.get())

    if num2 == 0:
        answer.config(text="Cannot divide by zero.")
    else:
        answer.config(text=f"The quotient of {num1} ÷ {num2} is {num1 / num2}.")


window = tk.Tk()
window.title("Simple Calculator")
window.geometry("500x350")


answer = tk.Label(window, text="Enter two numbers.",
                  font=("Arial", 14))
answer.pack(pady=15)


frame = tk.Frame(window, bg="lightblue", padx=20, pady=20)
frame.pack()


tk.Label(frame, text="Enter 1st Number:",
         font=("Arial", 12), bg="lightblue").grid(row=0, column=0, padx=10, pady=10)

entry1 = tk.Entry(frame)
entry1.grid(row=0, column=1)

tk.Label(frame, text="Enter 2nd Number:",
         font=("Arial", 12), bg="lightblue").grid(row=1, column=0, padx=10, pady=10)

entry2 = tk.Entry(frame)
entry2.grid(row=1, column=1)

tk.Button(frame, text="Add", width=12,
          command=add).grid(row=2, column=0, pady=10)

tk.Button(frame, text="Subtract", width=12,
          command=subtract).grid(row=2, column=1)

tk.Button(frame, text="Multiply", width=12,
          command=multiply).grid(row=3, column=0, pady=10)

tk.Button(frame, text="Divide", width=12,
          command=divide).grid(row=3, column=1)

window.mainloop()
