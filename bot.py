import torch
print(torch.cuda.is_available())  # يجب أن يطبع True
print(torch.version.cuda)         # مثلا 12.1
