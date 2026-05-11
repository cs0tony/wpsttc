/**
 * WPS Excel 翻译模块
 * 使用 Microsoft Translator API 将英文单元格翻译为中文
 */

// 检查文本是否需要翻译
function shouldBeTranslated(text) {
  const translatePattern =
    /[^\u4e00-\u9fa5\u3000-\u303F\uFF00-\uFF0F\uFF1A-\uFF20\uFF3B-\uFF40\uFF5B-\uFF65\u0030-\u0039\u0020-\u002F\u003A-\u0040\u005B-\u0060\u007B-\u007E]/; // 非中文、数字和标点符号
  return translatePattern.test(text);
}

// 翻译工厂函数（带缓存）
function translateFactory(cache = true) {
  const translateMemory = {};

  return async function translate(text, from, to) {
    if (cache) {
      const memoryRes = translateMemory[`${text}-${from}-${to}`];
      if (memoryRes) return memoryRes;
    }

    const token_url = 'https://edge.microsoft.com/translate/auth';

    let token = await fetch(token_url, {
      method: 'GET',
      headers: {
        'User-Agent':
          'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/113.0.0.0 Safari/537.36 Edg/113.0.1774.42'
      },
      responseType: 2
    });

    if (token.ok) {
      const url = `https://api-edge.cognitive.microsofttranslator.com/translate?api-version=3.0&from=${from}&to=${to}&includeSentenceLength=true`;

      const tokenText = await token.text();

      let res = await fetch(url, {
        method: 'POST',
        headers: {
          accept: '*/*',
          'accept-language': 'zh-TW,zh;q=0.9,ja;q=0.8,zh-CN;q=0.7,en-US;q=0.6,en;q=0.5',
          authorization: 'Bearer ' + tokenText,
          'cache-control': 'no-cache',
          'content-type': 'application/json',
          pragma: 'no-cache',
          'sec-ch-ua': '"Microsoft Edge";v="113", "Chromium";v="113", "Not-A.Brand";v="24"',
          'sec-ch-ua-mobile': '?0',
          'sec-ch-ua-platform': '"Windows"',
          'sec-fetch-dest': 'empty',
          'sec-fetch-mode': 'cors',
          'sec-fetch-site': 'cross-site',
          Referer: 'https://appsumo.com/',
          'Referrer-Policy': 'strict-origin-when-cross-origin',
          'User-Agent':
            'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/113.0.0.0 Safari/537.36 Edg/113.0.1774.42'
        },
        body: JSON.stringify([{ Text: text }])
      });

      if (res.ok) {
        let result = await res.json();
        if (result[0].translations) {
          const translateRes = result[0].translations[0].text.trim();
          translateMemory[`${text}-${from}-${to}`] = translateRes;
          return translateRes;
        } else {
          throw JSON.stringify(result);
        }
      } else {
        throw `Http Request Error\nHttp Status: ${res.status}\n${JSON.stringify(res.data)}`;
      }
    } else {
      throw 'Get Token Failed';
    }
  };
}

// 翻译所有单元格
async function translateAllCellsToChinese() {
  try {
    const excel = Application;
    const sheet = excel.ActiveSheet;
    const translate = translateFactory();

    if (!sheet) {
      alert('请先打开一个Excel工作表');
      return;
    }

    const usedRange = sheet.UsedRange;
    if (!usedRange) {
      alert('工作表为空');
      return;
    }

    const result = confirm('是否备份当前工作表？');

    if (result) {
      sheet.Copy(null, sheet);
      sheet.Activate();
    }

    const rowCount = usedRange.Rows.Count;
    const colCount = usedRange.Columns.Count;

    alert(`开始翻译，共 ${rowCount} 行 ${colCount} 列，请等待直到提示翻译完成！`);

    let translateCount = 0;
    let skipCount = 0;
    let cells = usedRange.Cells.Value2;
    // 判断如果cells不是数组，则创建一个二维数组
    let cellsIsArray = Array.isArray(cells);
    if (!cellsIsArray) {
      cells = [[cells]];
    }

    for (let row = 1; row <= rowCount; row++) {
      for (let col = 1; col <= colCount; col++) {
        const text = cells[row - 1][col - 1];

        if (text && typeof text === 'string' && text.trim()) {
          const trimmedText = text.trim();
          if (shouldBeTranslated(trimmedText)) {
            try {
              const translatedText = await translate(trimmedText, '', 'zh-Hans');

              if (translatedText && translatedText !== trimmedText) {
                cells[row - 1][col - 1] = translatedText;
                translateCount++;
              } else {
                skipCount++;
              }
            } catch (error) {
              console.log(`翻译单元格 [${row}, ${col}] 失败: ${error}`);
              skipCount++;
            }
          } else {
            skipCount++;
          }
        }
      }
    }

    if (!cellsIsArray) {
      usedRange.Cells.Value2 = cells[0][0];
    } else {
      usedRange.Cells.Value2 = cells;
    }

    alert(`翻译完成！\n成功翻译: ${translateCount} 个单元格\n跳过: ${skipCount} 个单元格`);
  } catch (error) {
    alert(`发生错误: ${error.message || error}`);
    console.log(error);
  }
}

// 翻译选中区域
async function translateSelectedRange() {
  try {
    const excel = Application;
    const sheet = excel.ActiveSheet;
    const selection = excel.Selection;
    const translate = translateFactory();

    if (!selection) {
      alert('请先选择一个区域');
      return;
    }

    const usedRange = sheet.UsedRange;

    if (!usedRange) {
      alert('工作表为空');
      return;
    }

    const intersectRange = excel.Intersect(selection, usedRange);

    const result = confirm('是否备份当前工作表？');

    if (result) {
      sheet.Copy(null, sheet);
      sheet.Activate();
    }

    const rowCount = intersectRange.Rows.Count;
    const colCount = intersectRange.Columns.Count;

    alert(`开始翻译选中的区域，共 ${rowCount} 行 ${colCount} 列，请等待直到提示翻译完成！`);

    let translateCount = 0;
    let skipCount = 0;
    let cells = intersectRange.Cells.Value2;
    // 判断如果cells不是数组，则创建一个二维数组
    let cellsIsArray = Array.isArray(cells);
    if (!cellsIsArray) {
      cells = [[cells]];
    }

    for (let row = 1; row <= rowCount; row++) {
      for (let col = 1; col <= colCount; col++) {
        const text = cells[row - 1][col - 1];

        if (text && typeof text === 'string' && text.trim()) {
          const trimmedText = text.trim();

          if (shouldBeTranslated(trimmedText)) {
            try {
              const translatedText = await translate(trimmedText, '', 'zh-Hans');

              if (translatedText && translatedText !== trimmedText) {
                cells[row - 1][col - 1] = translatedText;
                translateCount++;
              } else {
                skipCount++;
              }
            } catch (error) {
              console.log(`翻译单元格 [${row}, ${col}] 失败: ${error}`);
              skipCount++;
            }
          } else {
            skipCount++;
          }
        }
      }
    }

    if (!cellsIsArray) {
      intersectRange.Cells.Value2 = cells[0][0];
    } else {
      intersectRange.Cells.Value2 = cells;
    }

    alert(`翻译完成！成功翻译: ${translateCount} 个单元格\n跳过: ${skipCount} 个单元格`);
  } catch (error) {
    alert(`发生错误: ${error.message || error}`);
    console.log(error);
  }
}

// 主入口函数 - 显示选项对话框
function translateEntry() {
  const result = confirm('是否翻译整个工作表？\n点击「确定」翻译整个工作表\n点击「取消」翻译选中区域');

  if (result) {
    translateAllCellsToChinese();
  } else {
    translateSelectedRange();
  }
}
