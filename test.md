---
title: "Markdown 转 Word 测试文档"
author: "孙宜飞"
date: "2026-05-14"
lang: zh-CN
toc: true
---

# 一级标题：项目介绍

这是一个用于测试 Markdown → DOCX 转换效果的文档。

本测试文档主要用于检查：

- 中文排版
- Word 标题样式
- 目录生成
- 表格格式
- 图片缩放
- 代码块样式
- 数学公式
- 引用块
- 中英文混排

这里有一段 **加粗文字**。

这里有一段 *斜体文字*。

这里有一段 `行内代码`。

---

# 二级标题：正文排版测试

这是普通正文段落。

为了测试中文排版效果，我们需要一段稍长一些的中文文本。Markdown 转换成 Word 后，如果行距、字体、段间距设置不合理，会显得非常拥挤。因此需要重点观察：

1. 中文是否清晰
2. 行距是否舒适
3. 段前段后是否自然
4. 页边距是否合理
5. 标题与正文是否有层次感

下面是中英文混排测试：

Large Language Model（LLM）是一种基于 Transformer 架构的大规模神经网络模型。

YOLOv8 is widely used in real-time computer vision tasks.

---

# 二级标题：引用块测试

> 这是一个引用块。
>
> 引用块在 Word 中应该与正文有明显区别。
>
> 最好带有左侧边框或浅灰背景。

---

# 二级标题：列表测试

## 无序列表

- 苹果
- 香蕉
- 西瓜
    - 子项目 1
    - 子项目 2

## 有序列表

1. 第一步
2. 第二步
3. 第三步

---

# 二级标题：代码块测试

下面是 Python 代码：

```python
import torch
from ultralytics import YOLO

model = YOLO("best.pt")

results = model.predict(
    source="test.mp4",
    conf=0.5
)

for r in results:
    print(r.boxes)
```

下面是 C++ 代码：

```cpp
#include <iostream>
using namespace std;

int main() {
    cout << "Hello World" << endl;
    return 0;
}
```

观察点：

- 是否使用等宽字体
- 是否有背景色
- 是否有边框
- 是否保留缩进
- 是否代码高亮

---

# 二级标题：数学公式测试

## 行内公式

这是一个行内公式：$E = mc^2$

## 独立公式

$$
f(x)=ax^2+bx+c
$$

$$
\int_0^1 x^2 dx = \frac{1}{3}
$$

$$
\mathbf{Attention}(Q,K,V)=softmax\left(\frac{QK^T}{\sqrt{d_k}}\right)V
$$

观察点：

- 数学公式是否居中
- 字体是否正常
- Word 中是否可编辑
- 是否乱码

---

# 二级标题：表格测试

## 普通表格

| 姓名 | 学号 | 专业 | 成绩 |
|------|------|------|------|
| 张三 | 1001 | 人工智能 | 95 |
| 李四 | 1002 | 数据科学 | 91 |
| 王五 | 1003 | 计算机科学 | 98 |

## 长表格

| 模块 | 功能 | 描述 |
|------|------|------|
| YOLOv8 | 目标检测 | 用于检测盲道方向 |
| OpenCV | 图像处理 | 负责视频读取与绘制 |
| Ollama | 大语言模型 | 用于生成语音提示 |
| pyttsx3 | TTS | 实现语音播报 |
| Flask | Web 服务 | 提供前端页面 |
| Pandoc | 文档转换 | Markdown 与 DOCX 转换 |
| python-docx | Word 后处理 | 用于美化 Word 文档 |

观察点：

- 表头是否加粗
- 是否有边框
- 是否自动居中
- 是否会挤压文字
- 长表格分页是否正常

---

# 二级标题：图片测试

下面插入一张图片。

![测试图片](test_image.png)

观察点：

- 图片是否自动居中
- 是否自动缩放
- 是否超出页面
- 是否保留清晰度

---

# 二级标题：超链接测试

OpenAI 官网：

https://openai.com

GitHub：

https://github.com

---

# 二级标题：分割线测试

下面是分割线：

---

上面应该显示一条水平线。

---

# 二级标题：复杂混排测试

## AI 编译优化

在 AI 编译领域中，Kernel Fusion、Operator Lowering、Memory Scheduling 都非常重要。

例如：

```python
y = relu(matmul(x, w) + b)
```

编译器可能优化成：

```text
FusedMatMulBiasRelu
```

这样可以减少：

- Kernel Launch Overhead
- GPU Memory Access
- Intermediate Tensor Copy

同时提升吞吐量（Throughput）。

---

# 三级标题：最终测试结论

如果 DOCX 最终效果满足：

- 中文排版自然
- 标题层次清晰
- 代码块美观
- 表格规范
- 图片居中
- 数学公式正常
- 页面不拥挤

则说明转换器已经具备较高可用性。

---

# 附录

## 附录 A：JSON 示例

```json
{
  "model": "deepseek-chat",
  "temperature": 0.7,
  "stream": true
}
```

## 附录 B：Shell 示例

```bash
pandoc test.md \
-o test.docx \
--reference-doc=reference.docx
```
