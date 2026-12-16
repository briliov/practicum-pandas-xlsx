import pandas as pd

data = {
    'Имя': ['Анна', 'Борис', 'Виктор'],
    'Возраст': [25, 30, 35],
    'Город': ['Москва', 'Питер', 'Казань'],
}

df = pd.DataFrame(data)

# Сохраняем в Excel
df.to_excel('сотрудники.xlsx', index=False)
