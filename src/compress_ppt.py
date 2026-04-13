import os
from pathlib import Path
import win32com.client
from pptx import Presentation
from pptx.util import Inches
from PIL import Image
import pythoncom
import win32gui
import time
import traceback


def ppt_to_images(ppt_path, img_output_dir=None, img_resolution=(1280, 720), max_retries=3):
    """
    用PowerPoint COM组件导出PPT页面为图片（移除Exclusive参数，兼容所有版本）
    :param ppt_path: 原PPT文件路径
    :param img_output_dir: 图片输出目录
    :param img_resolution: 目标图片分辨率
    :param max_retries: 每页最大重试次数
    :return: 成功导出的图片文件路径列表
    """
    # 处理输出目录
    if not img_output_dir:
        ppt_dir = os.path.dirname(ppt_path)
        img_output_dir = os.path.join(ppt_dir, "ppt_pages_images")
    Path(img_output_dir).mkdir(exist_ok=True)

    # 初始化COM组件
    pythoncom.CoInitialize()

    ppt_app = None
    presentation = None
    img_paths = []

    try:
        # 启动PowerPoint程序（增加启动等待时间）
        ppt_app = win32com.client.DispatchEx("PowerPoint.Application")
        ppt_app.DisplayAlerts = 0  # 不显示任何提示框
        time.sleep(1)  # 延长等待时间，确保程序完全启动

        # 最小化PowerPoint窗口
        win32gui.EnumWindows(
            lambda hwnd, name: win32gui.ShowWindow(hwnd, 6) if name in win32gui.GetWindowText(
                hwnd) and win32gui.IsWindowVisible(hwnd) else None,
            "Microsoft PowerPoint"
        )

        # 关键修改：移除Exclusive参数（兼容旧版本PowerPoint）
        presentation = ppt_app.Presentations.Open(
            FileName=ppt_path,
            ReadOnly=True,
            WithWindow=True
        )
        time.sleep(1)  # 等待PPT完全加载

        slide_count = presentation.Slides.Count
        print(f"开始导出PPT页面为图片，共 {slide_count} 页...")

        for idx in range(1, slide_count + 1):
            retry_count = 0
            success = False
            while retry_count < max_retries and not success:
                try:
                    # 重试获取幻灯片对象
                    slide = presentation.Slides(idx)
                    img_filename = f"第{idx}页.png"
                    img_path = os.path.join(img_output_dir, img_filename)

                    # 导出图片（无额外参数，兼容所有版本）
                    slide.Export(FileName=img_path, FilterName="PNG")

                    # 调整分辨率并压缩
                    with Image.open(img_path) as img:
                        # 兼容低版本Pillow的缩放模式
                        try:
                            img.thumbnail(img_resolution, Image.Resampling.LANCZOS)
                        except AttributeError:
                            img.thumbnail(img_resolution, Image.LANCZOS)
                        # 白色背景补白，避免黑边
                        background = Image.new('RGB', img_resolution, (255, 255, 255))
                        offset = ((img_resolution[0] - img.size[0]) // 2, (img_resolution[1] - img.size[1]) // 2)
                        background.paste(img, offset)
                        background.save(img_path, "PNG", optimize=True, quality=85)

                    img_paths.append(img_path)
                    print(f"✅ 已导出并压缩：{img_filename}")
                    success = True

                except Exception as e:
                    retry_count += 1
                    error_msg = str(e)[:50] + "..." if len(str(e)) > 50 else str(e)
                    print(f"⚠️  第{idx}页导出失败（重试 {retry_count}/{max_retries}）：{error_msg}")
                    time.sleep(0.5)  # 重试前等待

            if not success:
                print(f"❌ 第{idx}页经{max_retries}次重试仍失败，跳过该页")

        print(f"\n导出完成！成功导出 {len(img_paths)}/{slide_count} 页")
        print(f"所有图片已保存到：{img_output_dir}")
        return img_paths

    except Exception as e:
        print(f"\n❌ 整体导出过程出错：{str(e)}")
        traceback.print_exc()
        return img_paths

    finally:
        # 确保资源释放（关键！避免PowerPoint进程残留）
        if presentation:
            try:
                presentation.Close()
            except:
                pass
        if ppt_app:
            try:
                ppt_app.Quit()
            except:
                pass
        pythoncom.CoUninitialize()
        # 强制结束残留的PowerPoint进程
        os.system("taskkill /f /im POWERPNT.EXE 2>nul")


def images_to_compressed_ppt(img_paths, output_ppt_path):
    """用图片生成压缩后的PPT（增加容错）"""
    if not img_paths:
        print("⚠️  没有可用的图片，无法生成压缩PPT")
        return

    prs = Presentation()
    prs.slide_width = Inches(16)
    prs.slide_height = Inches(9)
    slide_layout = prs.slide_layouts[6]  # 空白版式

    print(f"\n开始生成压缩版PPT（共 {len(img_paths)} 页）...")
    success_count = 0
    for idx, img_path in enumerate(img_paths, start=1):
        try:
            # 检查图片文件是否有效
            if not os.path.exists(img_path) or os.path.getsize(img_path) < 1024:
                print(f"⚠️  图片 {os.path.basename(img_path)} 无效或过小，跳过")
                continue

            slide = prs.slides.add_slide(slide_layout)
            # 插入图片并铺满幻灯片
            left = top = Inches(0)
            width = prs.slide_width
            height = prs.slide_height
            slide.shapes.add_picture(
                img_path, left=left, top=top, width=width, height=height
            )
            print(f"✅ 已添加第{idx}页图片")
            success_count += 1
        except Exception as e:
            print(f"⚠️  添加第{idx}页图片失败：{str(e)[:30]}...，跳过")

    if success_count > 0:
        prs.save(output_ppt_path)
        print(f"\n🎉 压缩版PPT已保存到：{output_ppt_path}")
        print(f"成功添加 {success_count}/{len(img_paths)} 页图片")
    else:
        print(f"\n❌ 没有有效图片可添加到PPT，生成失败")


def main():
    # -------------------------- 配置参数 --------------------------
    original_ppt_path = r"G:\city_U\个人资料\[ZHAO] Self Intro. 香港城市大学访学面试.pptx"
    img_output_dir = None  # 默认：原PPT同级的ppt_pages_images文件夹
    img_resolution = (1280, 720)  # 平衡清晰度和体积，可改为(1024,576)减小体积
    max_retries = 3  # 每页最大重试次数
    # 压缩后PPT路径
    output_ppt_dir = os.path.dirname(original_ppt_path)
    original_ppt_name = os.path.basename(original_ppt_path)
    compressed_ppt_name = f"[压缩版]{original_ppt_name}"
    output_ppt_path = os.path.join(output_ppt_dir, compressed_ppt_name)
    # --------------------------------------------------------------

    # 检查原PPT文件是否存在
    if not os.path.exists(original_ppt_path):
        print(f"❌ 原PPT文件不存在：{original_ppt_path}")
        return

    # 1. PPT转图片（带重试和容错）
    img_paths = ppt_to_images(
        ppt_path=original_ppt_path,
        img_output_dir=img_output_dir,
        img_resolution=img_resolution,
        max_retries=max_retries
    )

    # 2. 图片转压缩PPT（带容错）
    if img_paths:
        images_to_compressed_ppt(
            img_paths=img_paths,
            output_ppt_path=output_ppt_path
        )
    else:
        print("\n❌ 没有成功导出的图片，无法生成压缩PPT")

    print(f"\n📊 所有操作结束！")
    print(f"原PPT：{original_ppt_path}")
    print(f"图片目录：{img_output_dir or os.path.join(os.path.dirname(original_ppt_path), 'ppt_pages_images')}")
    print(f"压缩PPT（若生成）：{output_ppt_path}")


if __name__ == "__main__":
    # 检查依赖
    try:
        import win32com.client
        import win32gui
        from PIL import Image
        from pptx import Presentation
    except ImportError as e:
        missing_lib = str(e).split("'")[1]
        print(f"⚠️  缺少依赖库：{missing_lib}")
        if missing_lib in ["win32com.client", "win32gui"]:
            print("请运行以下命令安装：pip install pywin32")
        elif missing_lib == "PIL":
            print("请运行以下命令安装：pip install pillow")
        elif missing_lib == "pptx":
            print("请运行以下命令安装：pip install python-pptx")
        exit(1)

    main()