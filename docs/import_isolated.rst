``Slides.import_isolated()`` 使用说明
=====================================

功能
----

把另一份**已打开**的 ``Presentation`` 中选定的幻灯片，复制成一批与外部文件、网址完全
隔离的新页，追加到当前文稿末尾。新页只引用目标文稿包内部的部件，不会带入外部关系、
嵌入附件或备注。

方法签名
--------

.. code-block:: python

    Slides.import_isolated(source, slide_ids) -> list[Slide]

- ``source``：另一份已经打开的 ``pptx.Presentation``，其 ``slide_width``、
  ``slide_height`` 必须与目标文稿完全相同，且不能是目标文稿自身。
- ``slide_ids``：非空 ``list``，元素是源页的整数 ``slide_id``（即
  ``slide.slide_id``）。不接受布尔值、重复值；列表顺序就是追加顺序。
- 返回值：新创建的 ``Slide`` 列表，顺序与 ``slide_ids`` 一致。

最小示例
--------

.. code-block:: python

    from pptx import Presentation

    dest = Presentation("master.pptx")
    source = Presentation("external_deck.pptx")

    # 选择源文稿的第 1、3 页（按 slide_id 而非位置索引）
    wanted_ids = [source.slides[0].slide_id, source.slides[2].slide_id]

    new_slides = dest.slides.import_isolated(source, wanted_ids)
    dest.save("master_merged.pptx")

支持与拒绝的内容
----------------

新页会按原顺序、原名称复制形状，并保留文本、``left/top/width/height``、图片字节、
以及形状文本的字体格式。

**允许的形状**

- 普通文本框（``p:sp``，``txBox="1"``），且必须包含文本；
- 带文本的占位符（是否仍是占位符不做要求，文字始终可编辑，即使目标文稿没有对应
  版式）；
- 嵌入 **PNG 或 JPEG** 的图片（``p:pic``），同一次调用内相同图片只保存一份。

**允许的幻灯片关系**

- 幻灯片版式关系（复制时改挂到目标文稿自己的版式）；
- 备注关系（备注不会被复制）；
- 内嵌图片关系；
- 指向**本批**源页的内部跳转关系（``ppaction://hlinksldjump``）。

**会触发 ``ValueError`` 的情况**

- 参数不合法：空列表、不是列表、含布尔值/非整数/重复值、源不是 ``Presentation``、
  源与目标是同一文稿、页面宽高不一致、``slide_id`` 在源文稿中不存在；
- 形状不受支持：自选图形、组合、连接符、表格/图表等 ``graphicFrame``、图片占位符、
  空文本框、无文本的形状等；
- 关系不受支持：任何外部关系（超链接网址、外部文件、链接图片等）、备注/版式之外
  未被形状使用的“悬空”关系、背景图片、媒体/图表/OLE/嵌入包等；
- 动作不受支持：悬停动作、外部超链接、宏、运行程序、跳转到本批之外的页等；
- 幻灯片带有 ``p:timing``、``p:transition``、``p:extLst``、``p:custDataLst``、
  ``p:controls`` 等无法隔离复制的结构。

跳转重映射
----------

源形状上的点击跳转若目标也在本批 ``slide_ids`` 中，会自动改指到新页；导入后可用

.. code-block:: python

    shape.click_action.target_slide  # -> 本批对应的新 Slide

读回。两页互跳同样支持。跳向本批之外页面的动作一律拒绝整批导入。

原子性与独立性
--------------

- 所有校验在修改目标文稿**之前**完成；一旦抛 ``ValueError``，本批一页都不会追加，
  目标文稿保存后的内容与调用前一致。
- ``dest.save()`` 保存再重新打开后，形状文本、几何、图片字节与跳转均保留。
- 对同一批源页重复调用会得到两批互相独立的新页（新的幻灯片部件、新的 slide
  id）；编辑其中一批的文字不会影响另一批，也不会改动源文稿。
- 源文稿在整个过程中不会被修改，无需先保存。

错误处理示例
------------

.. code-block:: python

    try:
        new_slides = dest.slides.import_isolated(source, [slide_id])
    except ValueError as err:
        print(f"导入失败，目标文稿未被修改: {err}")
