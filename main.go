package main

import (
	"fmt"
	"os"
	"os/exec"
	"path/filepath"
	"regexp"
	"strings"
	"syscall"

	"fyne.io/fyne/v2"
	"fyne.io/fyne/v2/app"
	"fyne.io/fyne/v2/container"
	"fyne.io/fyne/v2/dialog"
	"fyne.io/fyne/v2/widget"
	"github.com/xuri/excelize/v2"
)

// fixedWidthLayout 是一个固定宽度的布局实现
type fixedWidthLayout struct {
	width float32
}

// Layout 实现 fyne.Layout 接口
func (l *fixedWidthLayout) Layout(objects []fyne.CanvasObject, size fyne.Size) {
	for _, obj := range objects {
		obj.Resize(fyne.NewSize(l.width, size.Height))
		obj.Move(fyne.NewPos(0, 0))
	}
}

// MinSize 实现 fyne.Layout 接口
func (l *fixedWidthLayout) MinSize(objects []fyne.CanvasObject) fyne.Size {
	return fyne.NewSize(l.width, 0)
}

// SensitiveRegex 敏感词正则表达式
// 用于检测Excel文件中的敏感词
// 支持两种格式：
// - 15位：纯数字格式
// - 18位：17位数字 + 1位校验位（数字或X/x）
var SensitiveRegex = regexp.MustCompile(`(^\d{15}$)|(^\d{18}$)|(^\d{17}(\d|X|x)$)`)

// SensitiveTextRegex 敏感词文本正则表达式
// 用于检测Excel文件中是否包含"身份证"文本
var SensitiveTextRegex = regexp.MustCompile(`身份证`)

// ExcelFile 存储Excel文件信息的结构体
// 用于在扫描后存储和展示Excel文件的相关信息
// 包括文件路径、文件名、是否包含敏感词以及第一个找到的敏感词
// 该结构体是程序核心数据结构之一，用于在UI界面中展示扫描结果
type ExcelFile struct {
	Path           string // 文件的完整路径，用于打开文件
	Name           string // 文件名（不含路径），用于展示
	HasSensitive   bool   // 是否包含敏感词，用于设置文件显示颜色
	FirstSensitive string // 第一个找到的敏感词，用于在列表中直接展示
	Selected       bool   // 是否被选中，用于实现多选功能
}

// main 程序的入口函数
// 负责初始化应用程序、创建UI界面、设置事件处理函数
// 是整个程序的控制中心，协调各个组件的工作
// 主要流程：
// 1. 创建应用实例和主窗口
// 2. 初始化UI组件（路径选择、模式选择、文件列表等）
// 3. 设置事件处理函数（扫描按钮点击、文件点击等）
// 4. 显示窗口并启动事件循环
func main() {
	print("开始\n")
	// 创建Fyne应用实例并指定唯一ID
	a := app.NewWithID("com.example.idcard-finder")
	// 创建主窗口，设置窗口标题
	window := a.NewWindow("Excel敏感词查找工具")

	// 设置应用图标（使用内嵌资源）
	window.SetIcon(resourceWhiteLogoSvg)

	// 设置窗口初始大小
	window.Resize(fyne.NewSize(1000, 600))

	// 当前文件列表，存储扫描到的Excel文件信息
	// 用于在UI中展示扫描结果
	var currentFiles []ExcelFile
	var filteredFiles []ExcelFile  // 过滤后的文件列表
	var filesToDelete []ExcelFile  // 待删除文件列表
	var filterEnabled bool = false // 过滤状态：false显示所有文件，true仅显示带身份证的文件

	// 获取桌面路径作为默认扫描路径
	defaultPath := getDesktopPath()
	// 创建路径输入框，用于显示和编辑扫描路径
	pathEntry := widget.NewEntry()
	// 设置默认扫描路径为桌面
	pathEntry.SetText(defaultPath)

	// 创建路径选择按钮，用于通过文件对话框选择扫描路径
	pathButton := widget.NewButton("选择路径", func() {
		// 创建文件夹选择对话框
		fileDialog := dialog.NewFolderOpen(func(list fyne.ListableURI, err error) {
			// 处理对话框返回的结果
			if err != nil {
				// 显示错误信息
				dialog.NewError(err, window).Show()
				return
			}
			if list != nil {
				// 更新路径输入框的内容为选择的路径
				pathEntry.SetText(list.Path())
			}
		}, window)
		// 显示文件夹选择对话框
		fileDialog.Show()
	})

	// 创建扫描模式选择器，提供两种扫描模式
	// 普通模式：检查Excel文件的所有行
	// 抽查模式：仅检查Excel文件的前20行，提高扫描速度
	modeSelect := widget.NewSelect([]string{"普通模式", "抽查模式"}, func(value string) {
		// 模式选择逻辑（当前实现中模式选择会在扫描时处理）
	})
	// 设置默认扫描模式为普通模式
	modeSelect.SetSelected("普通模式")

	// 初始化filteredFiles为currentFiles
	filteredFiles = currentFiles

	// 创建文件列表控件，用于展示扫描到的Excel文件信息
	// 文件列表的三个关键函数：
	// 1. Length函数：返回列表项数量
	// 2. CreateItem函数：创建列表项UI
	// 3. UpdateItem函数：更新列表项内容

	// 添加变量跟踪当前选中的列表项索引
	var selectedItemIndex widget.ListItemID = -1

	// 预声明deleteList变量，以便在list的回调中使用
	var deleteList *widget.List

	list := widget.NewList(
		// Length函数：返回过滤后文件列表的长度
		func() int { return len(filteredFiles) },
		// CreateItem函数：创建列表项的UI结构
		// 使用HBox容器包含状态按钮和文件信息的VBox容器
		func() fyne.CanvasObject {
			// 创建加号按钮，用于添加文件到待删除列表
			statusButton := widget.NewButton("+", func() {})
			statusButton.Resize(fyne.NewSize(20, 20))

			// 创建文件信息的VBox容器
			infoContainer := container.NewVBox(widget.NewLabel(""), widget.NewLabel(""))

			// 使用HBox容器包含状态按钮和文件信息
			return container.NewHBox(statusButton, infoContainer)
		},
		// UpdateItem函数：更新列表项的内容
		func(id widget.ListItemID, o fyne.CanvasObject) {
			// 检查索引是否越界
			if id >= len(filteredFiles) {
				return
			}
			// 获取当前文件信息
			file := filteredFiles[id]

			// 转换为HBox容器
			mainContainer := o.(*fyne.Container)

			// 获取状态按钮和文件信息容器
			if len(mainContainer.Objects) < 2 {
				return
			}

			// 获取状态按钮
			statusButton := mainContainer.Objects[0].(*widget.Button)

			// 获取文件信息的VBox容器
			infoContainer := mainContainer.Objects[1].(*fyne.Container)

			// 确保文件信息容器有足够的标签
			if len(infoContainer.Objects) < 2 {
				infoContainer.Objects = []fyne.CanvasObject{widget.NewLabel(""), widget.NewLabel("")}
			}

			// 获取路径标签和敏感词标签
			pathLabel := infoContainer.Objects[0].(*widget.Label)
			sensitiveLabel := infoContainer.Objects[1].(*widget.Label)

			// 设置加号按钮的点击事件
			statusButton.OnTapped = func() {
				// 检查文件是否已在待删除列表中
				isInDeleteList := false
				for _, f := range filesToDelete {
					if f.Path == file.Path {
						isInDeleteList = true
						break
					}
				}

				if !isInDeleteList {
					// 添加到待删除列表
					filesToDelete = append(filesToDelete, file)

					// 刷新待删除文件列表
					if deleteList != nil {
						deleteList.Refresh()
					}
				}
			}

			// 根据是否包含敏感词设置不同的显示样式
			if file.HasSensitive {
				// 如果包含敏感词，显示为红色（🔴）
				pathLabel.SetText(fmt.Sprintf("🔴 %s", file.Path))
				// 如果有敏感词，显示第一个找到的敏感词
				if file.FirstSensitive != "" {
					sensitiveLabel.SetText(fmt.Sprintf("   敏感词: %s", file.FirstSensitive))
				} else {
					sensitiveLabel.SetText("")
				}
			} else {
				// 如果不包含敏感词，显示为绿色（🟢）
				pathLabel.SetText(fmt.Sprintf("🟢 %s", file.Path))
				sensitiveLabel.SetText("")
			}
		},
	)

	// 创建一个用于展示文件属性的文本框
	contentLabel := widget.NewLabel("单击文件查看详细内容，双击文件打开")
	contentLabel.Wrapping = fyne.TextWrapWord
	contentLabel.Alignment = fyne.TextAlignLeading

	// 创建一个用于展示文件内容的文本框
	var contentTextLabel *widget.Label
	contentTextLabel = widget.NewLabel("点击文件查看内容")
	contentTextLabel.Wrapping = fyne.TextWrapWord
	contentTextLabel.Alignment = fyne.TextAlignLeading

	// 设置文件列表的选择事件处理函数
	list.OnSelected = func(id widget.ListItemID) {
		// 更新当前选中的列表项索引
		selectedItemIndex = id
		// 检查索引是否有效
		if id >= len(filteredFiles) {
			return
		}

		// 获取当前文件信息
		file := filteredFiles[id]

		// 构建文件内容展示
		var content string
		if file.HasSensitive {
			content = fmt.Sprintf("文件名: %s\n文件路径: %s\n包含敏感词: 是\n第一个敏感词: %s",
				file.Name, file.Path, file.FirstSensitive)
		} else {
			content = fmt.Sprintf("文件名: %s\n文件路径: %s\n包含敏感词: 否",
				file.Name, file.Path)
		}

		// 更新展示内容
		contentLabel.SetText(content)

		// 在goroutine中读取文件内容，避免阻塞UI线程
		go func() {
			// 读取文件内容
			fileContent := readExcelFileContent(file.Path, file.HasSensitive, file.FirstSensitive)

			// 使用fyne.DoAndWait确保UI更新在主线程中进行
			fyne.DoAndWait(func() {
				contentTextLabel.SetText(fileContent)
				contentTextLabel.Refresh()
			})
		}()
	}

	// 创建进度条控件
	progressBar := widget.NewProgressBar()
	progressBar.Hide() // 初始隐藏

	// 创建过滤按钮
	filterButton := widget.NewButton("🔴 显示所有带敏感词的文件", nil)
	filterButton.OnTapped = func() {
		filterEnabled = !filterEnabled
		// 应用过滤
		if filterEnabled {
			filteredFiles = []ExcelFile{}
			for _, file := range currentFiles {
				if file.HasSensitive {
					// 复制文件信息
					filteredFiles = append(filteredFiles, file)
				}
			}
			filterButton.SetText("🟢 显示所有文件")
		} else {
			// 直接使用currentFiles
			filteredFiles = currentFiles
			filterButton.SetText("🔴 显示所有带敏感词的文件")
		}
		list.Refresh()
	}

	// 创建扫描按钮，触发文件扫描流程
	scanButton := widget.NewButton("扫描Excel文件", nil)
	scanButton.OnTapped = func() {
		// 点击后禁用按钮，防止重复点击
		scanButton.Disable()
		// 立即显示进度条
		progressBar.SetValue(0)
		progressBar.Show()
		// 获取用户输入的扫描路径
		path := pathEntry.Text
		// 调用扫描文件函数，传递scanButton作为参数
		scanFiles(window, path, modeSelect, list, progressBar, &currentFiles, &filteredFiles, &filterEnabled, scanButton)
	}

	// 创建待删除文件列表
	deleteList = widget.NewList(
		// Length函数：返回待删除文件列表的长度
		func() int { return len(filesToDelete) },
		// CreateItem函数：创建列表项的UI结构
		func() fyne.CanvasObject {
			// 创建减号按钮，用于从待删除列表中移除
			removeButton := widget.NewButton("-", func() {})
			removeButton.Resize(fyne.NewSize(20, 20))

			// 创建文件信息的标签
			fileLabel := widget.NewLabel("")

			// 使用HBox容器包含按钮和文件信息
			return container.NewHBox(removeButton, fileLabel)
		},
		// UpdateItem函数：更新列表项的内容
		func(id widget.ListItemID, o fyne.CanvasObject) {
			// 检查索引是否越界
			if id >= len(filesToDelete) {
				return
			}
			// 获取当前文件信息
			file := filesToDelete[id]

			// 转换为HBox容器
			mainContainer := o.(*fyne.Container)

			// 获取按钮和标签
			if len(mainContainer.Objects) < 2 {
				return
			}

			// 获取移除按钮
			removeButton := mainContainer.Objects[0].(*widget.Button)

			// 获取文件标签
			fileLabel := mainContainer.Objects[1].(*widget.Label)

			// 设置文件标签文本
			fileLabel.SetText(file.Path)

			// 设置移除按钮的点击事件
			removeButton.OnTapped = func() {
				// 从待删除列表中移除
				if id < len(filesToDelete) {
					filesToDelete = append(filesToDelete[:id], filesToDelete[id+1:]...)
					// 刷新待删除文件列表
					deleteList.Refresh()
					// 刷新主文件列表，更新按钮状态
					list.Refresh()
				}
			}
		},
	)

	// 创建批量删除按钮
	batchDeleteButton := widget.NewButton("批量删除", func() {
		// 检查是否有待删除的文件
		if len(filesToDelete) == 0 {
			// 如果没有待删除的文件，显示提示
			dialog.ShowInformation("提示", "没有添加任何待删除文件", window)
			return
		}

		// 添加删除确认弹窗
		dialog.ShowConfirm("确认删除", fmt.Sprintf("确定要删除 %d 个待删除的文件吗？\n删除后无法恢复！", len(filesToDelete)),
			func(confirmed bool) {
				if confirmed {
					// 创建临时切片存储未删除的文件
					var remainingFiles []ExcelFile

					// 遍历当前文件列表，收集未删除的文件
					for _, file := range currentFiles {
						// 检查文件是否在待删除列表中
						shouldDelete := false
						for _, deleteFile := range filesToDelete {
							if file.Path == deleteFile.Path {
								shouldDelete = true
								break
							}
						}

						if !shouldDelete {
							remainingFiles = append(remainingFiles, file)
						} else {
							// 实际删除磁盘上的文件
							err := os.Remove(file.Path)
							if err != nil {
								fmt.Printf("删除文件失败: %v\n", err)
							}
						}
					}

					// 更新当前文件列表
					currentFiles = remainingFiles

					// 清空待删除文件列表
					filesToDelete = []ExcelFile{}

					// 根据当前过滤状态更新过滤后的文件列表
					if filterEnabled {
						// 如果过滤已启用，重新应用过滤
						filteredFiles = []ExcelFile{}
						for _, file := range currentFiles {
							if file.HasSensitive {
								filteredFiles = append(filteredFiles, file)
							}
						}
					} else {
						// 如果过滤未启用，直接使用当前文件列表
						filteredFiles = currentFiles
					}

					// 刷新列表
					list.Refresh()
					deleteList.Refresh()
				}
			}, window)
	})

	// 初始UI布局 - 手动创建表单风格的布局
	// 使用GridWithColumns创建2列布局，实现表单效果
	// 第一列是标签，第二列是控件
	topContainer := container.NewPadded(container.NewVBox(
		// 扫描路径行 - 4列布局
		container.NewGridWithColumns(3,
			widget.NewLabel("扫描路径: "), // 左侧标签
			pathEntry, pathButton,     // 右侧控件
		),
		// 扫描模式行 - 4列布局
		container.NewGridWithColumns(3,
			widget.NewLabel("扫描模式: "), // 左侧标签
			modeSelect, scanButton,    // 右侧控件
		),
		container.NewGridWithColumns(2,
			// 过滤按钮
			filterButton, // 批量删除按钮
			batchDeleteButton,
		),

		// 进度条
		progressBar,
	))

	// 已经在前面声明了contentTextLabel

	// 创建ScrollContainer包裹文件内容，支持滚动查看
	scrollContainer := container.NewScroll(contentTextLabel)
	scrollContainer.Resize(fyne.NewSize(300, 300))
	scrollContainer.SetMinSize(fyne.NewSize(300, 300))

	// 创建操作按钮
	openButton := widget.NewButton("打开", func() {
		if selectedItemIndex >= 0 && selectedItemIndex < len(filteredFiles) {
			file := filteredFiles[selectedItemIndex]
			openFile(file.Path)
		}
	})

	// 使用不同的变量名，避免重复声明
	deleteCurrentButton := widget.NewButton("删除", func() {
		if selectedItemIndex >= 0 && selectedItemIndex < len(filteredFiles) {
			file := filteredFiles[selectedItemIndex]

			// 添加删除确认弹窗
			dialog.ShowConfirm("确认删除", fmt.Sprintf("确定要删除文件 '%s' 吗？\n删除后无法恢复！", filepath.Base(file.Path)),
				func(confirmed bool) {
					if confirmed {
						deleteFile(&currentFiles, &filteredFiles, &filterEnabled, &file)
						list.Refresh()
						selectedItemIndex = -1
					}
				}, window)
		}
	})

	showInExplorerButton := widget.NewButton("在文件资源管理器中显示", func() {
		if selectedItemIndex >= 0 && selectedItemIndex < len(filteredFiles) {
			file := filteredFiles[selectedItemIndex]
			showInExplorer(file.Path)
		}
	})

	// 创建右侧面板，包含文件详情和内容
	fileDetails := container.NewVBox(
		widget.NewLabelWithStyle("文件详情", fyne.TextAlignCenter, fyne.TextStyle{Bold: true}),
		container.NewPadded(contentLabel),
		widget.NewLabelWithStyle("文件内容", fyne.TextAlignCenter, fyne.TextStyle{Bold: true}),
		container.NewPadded(scrollContainer),
		// 添加操作按钮
		container.NewGridWithColumns(2, openButton, deleteCurrentButton),
		showInExplorerButton,
	)

	// 创建SplitContainer，左侧显示文件列表，右侧显示待删除文件列表
	split := container.NewHSplit(
		list,
		deleteList,
	)

	// 设置初始分割比例（列表占60%，待删除文件列表占40%）
	split.Offset = 0.6

	// 创建主内容区域，包含顶部控件和分割容器
	mainContent := container.NewBorder(topContainer, nil, nil, nil, split)

	// 创建最终的水平分割布局，左侧是主内容，右侧是文件详情
	finalSplit := container.NewHSplit(
		mainContent,
		fileDetails,
	)

	// 设置右侧文件详情的宽度比例（主内容占70%，文件详情占30%）
	finalSplit.Offset = 0.7

	// 设置窗口内容
	window.SetContent(finalSplit)

	window.ShowAndRun()
}

// scanFiles 扫描指定路径下的Excel文件
// 参数：
// - window: 主窗口
// - path: 扫描路径
// - modeSelect: 扫描模式选择器
// - list: 文件列表控件
// - progressBar: 进度条控件
// - currentFiles: 当前文件列表指针
// - filteredFiles: 过滤后的文件列表指针
// - filterEnabled: 过滤状态指针
// - scanButton: 扫描按钮，用于控制扫描过程中的按钮状态
func scanFiles(window fyne.Window, path string, modeSelect *widget.Select, list *widget.List, progressBar *widget.ProgressBar, currentFiles *[]ExcelFile, filteredFiles *[]ExcelFile, filterEnabled *bool, scanButton *widget.Button) {
	// 检查路径是否为空
	if path == "" {
		// 如果路径为空，显示提示信息
		dialog.NewInformation("提示", "请选择扫描路径", window).Show()
		// 重新启用扫描按钮
		scanButton.Enable()
		return
	}

	// 检查路径是否存在
	if _, err := os.Stat(path); os.IsNotExist(err) {
		// 如果路径不存在，显示提示信息
		dialog.NewInformation("提示", "扫描路径不存在", window).Show()
		// 重新启用扫描按钮
		scanButton.Enable()
		return
	}

	// 清空之前的扫描结果
	*currentFiles = []ExcelFile{}
	*filteredFiles = []ExcelFile{}
	list.Refresh()

	// 在goroutine中执行扫描，避免UI阻塞
	go func() {
		// 收集所有Excel文件路径
		var excelFiles []struct {
			Path string
			Info os.FileInfo
		}

		// 遍历指定路径下的所有文件和子目录，只收集Excel文件
		err := filepath.Walk(path, func(path string, info os.FileInfo, err error) error {
			// 处理遍历错误
			if err != nil {
				// 忽略权限错误，继续扫描其他目录
				return nil
			}
			// 只收集Excel文件，减少磁盘操作
			if !info.IsDir() {
				ext := strings.ToLower(filepath.Ext(path))
				if ext == ".xlsx" || ext == ".xls" {
					excelFiles = append(excelFiles, struct {
						Path string
						Info os.FileInfo
					}{Path: path, Info: info})
				}
			}
			return nil
		})

		if err != nil {
			fyne.DoAndWait(func() {
				dialog.NewError(err, window).Show()
				// 重新启用扫描按钮
				scanButton.Enable()
			})
			return
		}

		// 初始化进度条计数器
		totalFiles := len(excelFiles)
		var processedFiles int
		for _, excelFile := range excelFiles {
			// 直接处理Excel文件，避免重复的文件系统调用
			// 判断当前扫描模式：普通模式或抽查模式
			isSampleMode := modeSelect.Selected == "抽查模式"
			// 检查Excel文件中是否包含敏感词
			hasSensitive, firstSensitive := checkSensitiveInExcel(excelFile.Path, isSampleMode)
			// 创建ExcelFile对象
			fileInfo := ExcelFile{
				Path:           excelFile.Path,
				Name:           excelFile.Info.Name(),
				HasSensitive:   hasSensitive,
				FirstSensitive: firstSensitive,
			}
			// 在UI线程中更新文件列表和进度条
			fyne.DoAndWait(func() {
				// 将文件信息添加到结果列表
				*currentFiles = append(*currentFiles, fileInfo)
				// 根据过滤状态更新filteredFiles
				if *filterEnabled {
					if hasSensitive {
						*filteredFiles = append(*filteredFiles, fileInfo)
					}
				} else {
					*filteredFiles = *currentFiles
				}
				// 刷新列表显示
				list.Refresh()
				// 更新进度条（使用0-1范围）
				processedFiles++
				if totalFiles > 0 {
					progressBar.SetValue(float64(processedFiles) / float64(totalFiles))
				}
			})
		}

		// 扫描完成后处理错误并隐藏进度条
		fyne.DoAndWait(func() {
			// 处理遍历过程中的错误
			if err != nil {
				dialog.NewError(err, window).Show()
			}
			// 隐藏进度条
			progressBar.Hide()
			// 重新启用扫描按钮
			scanButton.Enable()
		})
	}()
}

// processFile 处理单个文件，检查是否为Excel文件并查找敏感词
// 参数：
// - path: 文件路径
// - info: 文件信息
// - modeSelect: 扫描模式选择器
// - window: 主窗口
// - list: 文件列表控件
// - progressBar: 进度条控件
// - processedFiles: 已处理文件数指针
// readExcelFileContent 读取Excel文件内容
// 负责读取Excel文件的前10行内容，或敏感词附近的内容
// 参数：
// - filePath: 文件路径
// - hasSensitive: 是否包含敏感词
// - firstSensitive: 第一个敏感词
// 返回值：
// - 格式化后的文件内容字符串
func readExcelFileContent(filePath string, hasSensitive bool, firstSensitive string) string {
	// 打开Excel文件
	file, err := excelize.OpenFile(filePath)
	if err != nil {
		return fmt.Sprintf("无法打开文件: %v", err)
	}
	defer file.Close()

	// 获取第一个工作表
	firstSheet := file.GetSheetName(0)

	var content string

	// 如果包含敏感词，尝试查找敏感词附近的内容
	if hasSensitive && firstSensitive != "" {
		// 获取所有行
		rows, err := file.GetRows(firstSheet)
		if err != nil {
			return fmt.Sprintf("无法读取文件内容: %v", err)
		}

		content = fmt.Sprintf("工作表: %s\n\n", firstSheet)

		// 查找包含敏感词的行
		for rowIdx, row := range rows {
			// 限制最大行数，避免内容过多
			if rowIdx > 100 {
				content += "\n... (内容过长，已截断)"
				break
			}

			for _, cell := range row {
				if SensitiveRegex.MatchString(cell) || SensitiveTextRegex.MatchString(cell) {
					// 找到敏感词，展示该行前后各2行的内容
					startRow := rowIdx - 2
					if startRow < 0 {
						startRow = 0
					}

					endRow := rowIdx + 2
					if endRow >= len(rows) {
						endRow = len(rows) - 1
					}

					content += fmt.Sprintf("敏感词附近内容 (行 %d-%d):\n", startRow+1, endRow+1)

					for i := startRow; i <= endRow; i++ {
						content += fmt.Sprintf("行 %d: ", i+1)
						for j, cellVal := range rows[i] {
							if j > 0 {
								content += ", "
							}
							content += fmt.Sprintf("%s", cellVal)
						}
						content += "\n"
					}

					return content
				}
			}
		}

		// 如果没有找到敏感词，退而求其次，显示前10行
		content += "\n未找到指定敏感词，显示前10行: \n"
	}

	// 显示前10行内容
	content += fmt.Sprintf("工作表: %s\n\n", firstSheet)

	rows, err := file.GetRows(firstSheet)
	if err != nil {
		return fmt.Sprintf("无法读取文件内容: %v", err)
	}

	maxRows := 10
	if len(rows) < maxRows {
		maxRows = len(rows)
	}

	for i := 0; i < maxRows; i++ {
		content += fmt.Sprintf("行 %d: ", i+1)
		for j, cell := range rows[i] {
			if j > 0 {
				content += ", "
			}
			content += fmt.Sprintf("%s", cell)
		}
		content += "\n"
	}

	if len(rows) > maxRows {
		content += fmt.Sprintf("\n... 共 %d 行，显示前 %d 行", len(rows), maxRows)
	}

	return content
}

// - totalFiles: 总文件数
// - currentFiles: 当前文件列表指针
// - filteredFiles: 过滤后的文件列表指针
// - filterEnabled: 过滤状态指针
// 返回值：
// - error: 处理过程中的错误
func processFile(path string, info os.FileInfo, modeSelect *widget.Select, window fyne.Window, list *widget.List, progressBar *widget.ProgressBar, processedFiles *int, totalFiles int, currentFiles *[]ExcelFile, filteredFiles *[]ExcelFile, filterEnabled *bool) error {
	// 只处理文件，忽略目录
	if !info.IsDir() {
		// 获取文件扩展名并转换为小写
		ext := strings.ToLower(filepath.Ext(path))
		// 检查文件是否为Excel文件（.xlsx或.xls）
		if ext == ".xlsx" || ext == ".xls" {
			// 判断当前扫描模式：普通模式或抽查模式
			isSampleMode := modeSelect.Selected == "抽查模式"
			// 检查Excel文件中是否包含敏感词
			hasSensitive, firstSensitive := checkSensitiveInExcel(path, isSampleMode)
			// 创建ExcelFile对象
			excelFile := ExcelFile{
				Path:           path,
				Name:           info.Name(),
				HasSensitive:   hasSensitive,
				FirstSensitive: firstSensitive,
			}
			// 在UI线程中更新文件列表和进度条
			fyne.DoAndWait(func() {
				// 将文件信息添加到结果列表
				*currentFiles = append(*currentFiles, excelFile)
				// 根据过滤状态更新filteredFiles
				if *filterEnabled {
					if hasSensitive {
						*filteredFiles = append(*filteredFiles, excelFile)
					}
				} else {
					*filteredFiles = *currentFiles
				}
				// 刷新列表显示
				list.Refresh()
				// 更新进度条（使用0-1范围）
				*processedFiles++
				if totalFiles > 0 {
					progressBar.SetValue(float64(*processedFiles) / float64(totalFiles))
				}
			})
		}
	}
	return nil
}

// checkSensitiveInExcel 检查Excel文件中是否包含敏感词（身份证号格式或"身份证"文本），并返回第一个找到的敏感词
// 参数：
// - filePath: 要检查的Excel文件路径（绝对路径或相对路径）
// - isSampleMode: 是否使用抽查模式
//   - true: 抽查模式，只检查前100行（提高扫描速度）
//   - false: 普通模式，检查所有行
//
// 返回值：
// - bool: 是否在文件中找到敏感词
// - string: 第一个找到的敏感词（如果没有找到则返回空字符串）
func checkSensitiveInExcel(filePath string, isSampleMode bool) (bool, string) {
	// 尝试打开Excel文件
	f, err := excelize.OpenFile(filePath)
	if err != nil {
		// 如果打开文件失败，返回未找到敏感词
		return false, ""
	}
	// 确保文件在函数结束时关闭
	defer f.Close()

	// 遍历Excel文件中的所有工作表
	for _, sheet := range f.GetSheetList() {
		// 获取当前工作表的所有行
		rows, err := f.GetRows(sheet)
		if err != nil {
			// 如果获取行失败，跳过当前工作表
			continue
		}

		// 确定要检查的行数
		checkLimit := len(rows)
		// 如果是抽查模式且行数超过100，则只检查前100行
		if isSampleMode && checkLimit > 100 {
			checkLimit = 100
		}

		// 遍历行
		for i := 0; i < checkLimit; i++ {
			// 遍历当前行的所有单元格
			for _, cell := range rows[i] {
				// 使用正则表达式检查单元格内容是否为敏感词（身份证号格式）
				if SensitiveRegex.MatchString(cell) {
					// 如果找到敏感词，立即返回结果
					return true, cell
				}
				// 检查单元格内容是否包含"身份证"文本
				if SensitiveTextRegex.MatchString(cell) {
					// 如果找到"身份证"文本，返回true和"身份证"
					return true, "身份证"
				}
			}
		}
	}

	// 如果所有工作表都检查完后仍未找到敏感词，返回未找到
	return false, ""
}

// updateFileList 更新文件列表显示
// 参数：
// - list: 要更新的文件列表控件指针
// - files: 新的文件列表数据
// - currentFiles: 当前文件列表数据的指针，用于更新全局状态
// 功能：
// 1. 更新全局文件列表数据
// 2. 强制刷新UI控件以显示最新数据
// 注意事项：
// - 该函数应该在UI线程中调用（例如使用fyne.DoAndWait）
func updateFileList(list *widget.List, files []ExcelFile, currentFiles *[]ExcelFile) {
	// 更新全局文件列表数据
	*currentFiles = files
	// 强制刷新列表控件，确保UI显示最新数据
	// 这会触发列表的UpdateItem函数重新渲染所有可见项
	list.Refresh()
}

// getDesktopPath 获取用户桌面路径，用于设置默认的扫描路径
// 返回值：
// - string: 用户桌面的绝对路径，如果获取失败则返回当前目录(.)
// 功能：
// 1. 获取用户的主目录
// 2. 构建并返回桌面路径
// 注意事项：
// - 假设桌面目录名称为"Desktop"（Windows系统默认）
// - 如果获取主目录失败，返回当前目录作为备选
func getDesktopPath() string {
	// 获取用户的主目录
	homeDir, err := os.UserHomeDir()
	if err != nil {
		// 如果获取主目录失败，返回当前目录作为备选
		return "."
	}
	// 构建桌面路径并返回
	// 注意：不同操作系统的桌面目录名称可能不同
	return filepath.Join(homeDir, "Desktop")
}

// openFile 打开文件
func openFile(filePath string) {
	fmt.Printf("openFile函数被调用，文件路径: %s\n", filePath)

	// 使用os/exec包来执行命令，这样可以更好地处理路径中的空格和特殊字符
	cmd := exec.Command("cmd.exe", "/c", "start", "", filePath)
	// 设置隐藏窗口属性，避免显示命令行窗口
	cmd.SysProcAttr = &syscall.SysProcAttr{
		HideWindow: true,
	}
	// 执行命令并输出错误信息
	err := cmd.Run()
	if err != nil {
		fmt.Printf("执行命令失败: %v\n", err)
	} else {
		fmt.Printf("命令执行成功: %v\n", cmd)
	}
}

// deleteFile 从列表中删除指定的文件
func deleteFile(currentFiles *[]ExcelFile, filteredFiles *[]ExcelFile, filterEnabled *bool, file *ExcelFile) {
	// 先从磁盘上删除文件
	err := os.Remove(file.Path)
	if err != nil {
		fmt.Printf("删除文件失败: %v\n", err)
		return
	}

	// 从当前文件列表中删除
	var remainingFiles []ExcelFile
	for _, f := range *currentFiles {
		if f.Path != file.Path {
			remainingFiles = append(remainingFiles, f)
		}
	}
	*currentFiles = remainingFiles

	// 更新过滤后的文件列表
	if *filterEnabled {
		// 如果启用了过滤，重新应用过滤
		*filteredFiles = []ExcelFile{}
		for _, f := range *currentFiles {
			if f.HasSensitive {
				*filteredFiles = append(*filteredFiles, f)
			}
		}
	} else {
		// 否则直接使用当前文件列表
		*filteredFiles = *currentFiles
	}
}

// showInExplorer 在文件资源管理器中显示文件
func showInExplorer(filePath string) {
	fmt.Printf("showInExplorer函数被调用，文件路径: %s\n", filePath)

	// 使用 /select 参数选中文件
	cmd := exec.Command(`cmd`, `/c`, `explorer`, `/select,`+filePath)
	cmd.SysProcAttr = &syscall.SysProcAttr{
		HideWindow: true,
	}
	err := cmd.Start()
	if err != nil {
		fmt.Printf("执行命令失败: %v\n", err)
	}
}
