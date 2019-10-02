# Welcome to the QtXlsx wiki!

> *Read this in other languages: [English](https://github.com/j2doll/QXlsx/wiki), [한국어](https://github.com/j2doll/QXlsx/wiki/Home.KR)*

1. Basic reading data.

```cpp
	QXlsx::Document xlsx("ReadExcel.xlsx");
	if (xlsx.load())
	{
		int row = 1; int col = 1;
		Cell* cell = xlsx.cellAt(row, col);
		if (cell != NULL)
		{
			QVariant readValue = cell->readValue();
		}
	}
```
2. Basic writing data.
		
```cpp
	QXlsx::Document xlsx;			
	QVariant writeValue = QString("hello");
	int row = 1; int col = 1;
	xlsx.write(row, col, writeValue);
```

3. Add sheet

```cpp
		xlsx.addSheet("added sheet"); 
		xlsx.write(2, 2, "hello"); // current sheet is 'added sheet'.
```





