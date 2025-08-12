# 贡献指南 / Contributing Guide

感谢您对Excel数据批量复制工具项目的关注！我们欢迎各种形式的贡献。

Thank you for your interest in the Excel Data Batch Copy Tool project! We welcome all forms of contributions.

## 🤝 如何贡献 / How to Contribute

### 🐛 报告问题 / Reporting Issues

如果您发现了bug或有功能建议，请：

1. 检查 [现有Issues](https://github.com/jyjzbk/copyexcelcell/issues) 确保问题未被报告
2. 使用适当的Issue模板创建新Issue
3. 提供详细的问题描述和重现步骤
4. 包含相关的系统信息和日志文件

### 💡 功能建议 / Feature Requests

我们欢迎新功能建议：

1. 在 [Discussions](https://github.com/jyjzbk/copyexcelcell/discussions) 中讨论您的想法
2. 详细描述功能的用途和预期行为
3. 考虑功能的实现复杂度和用户需求
4. 如果可能，提供设计草图或示例

### 🔧 代码贡献 / Code Contributions

#### 开发环境设置 / Development Setup

1. **Fork项目** / Fork the repository
```bash
# 克隆您的fork / Clone your fork
git clone https://github.com/YOUR_USERNAME/copyexcelcell.git
cd copyexcelcell
```

2. **设置开发环境** / Set up development environment
```bash
# 创建虚拟环境 / Create virtual environment
python -m venv venv
venv\Scripts\activate  # Windows
# source venv/bin/activate  # Linux/Mac

# 安装依赖 / Install dependencies
pip install -r requirements.txt

# 安装开发依赖 / Install development dependencies
pip install pytest black flake8 mypy
```

3. **创建特性分支** / Create feature branch
```bash
git checkout -b feature/your-feature-name
```

#### 代码规范 / Code Standards

- **Python版本**: 支持Python 3.7+
- **代码风格**: 遵循PEP 8规范
- **格式化**: 使用black进行代码格式化
- **类型提示**: 推荐使用类型提示
- **文档字符串**: 使用中英文双语文档字符串

#### 代码示例 / Code Example
```python
def example_function(param1: str, param2: int) -> bool:
    """
    示例函数说明
    Example function description
    
    Args:
        param1: 参数1说明 / Parameter 1 description
        param2: 参数2说明 / Parameter 2 description
        
    Returns:
        bool: 返回值说明 / Return value description
    """
    # 实现代码
    return True
```

#### 提交规范 / Commit Convention

使用以下格式提交代码：

```
<type>(<scope>): <description>

[optional body]

[optional footer]
```

**类型 / Types:**
- `feat`: 新功能 / New feature
- `fix`: 修复bug / Bug fix
- `docs`: 文档更新 / Documentation update
- `style`: 代码格式 / Code style
- `refactor`: 重构 / Refactoring
- `test`: 测试 / Testing
- `chore`: 构建/工具 / Build/tooling

**示例 / Examples:**
```
feat(mapping): 添加可视化映射功能
fix(ui): 修复语言切换时界面更新问题
docs(readme): 更新安装说明
```

### 📝 文档贡献 / Documentation Contributions

文档改进同样重要：

1. **用户文档**: 改进使用手册和指南
2. **API文档**: 完善代码文档和注释
3. **翻译**: 帮助翻译文档到其他语言
4. **示例**: 提供更多使用示例和最佳实践

### 🧪 测试 / Testing

#### 运行测试 / Running Tests
```bash
# 运行所有测试 / Run all tests
pytest

# 运行特定测试 / Run specific tests
pytest tests/test_mapping.py

# 生成覆盖率报告 / Generate coverage report
pytest --cov=excel_copy_tool
```

#### 测试指南 / Testing Guidelines
- 为新功能编写测试
- 确保测试覆盖率不降低
- 测试应该快速且可靠
- 包含正面和负面测试用例

## 📋 Pull Request流程 / Pull Request Process

1. **确保代码质量** / Ensure code quality
   - 运行所有测试并确保通过
   - 使用black格式化代码
   - 运行flake8检查代码风格
   - 添加必要的测试

2. **更新文档** / Update documentation
   - 更新相关的用户文档
   - 添加或更新代码注释
   - 更新CHANGELOG.md

3. **创建Pull Request** / Create Pull Request
   - 使用清晰的标题和描述
   - 引用相关的Issues
   - 添加适当的标签
   - 请求代码审查

4. **响应反馈** / Respond to feedback
   - 及时回应审查意见
   - 根据建议修改代码
   - 保持讨论的专业性

## 🎯 贡献领域 / Areas for Contribution

### 🔧 技术改进 / Technical Improvements
- **性能优化**: 大文件处理性能提升
- **内存管理**: 减少内存占用
- **错误处理**: 更好的错误恢复机制
- **代码重构**: 提高代码可维护性

### 🎨 用户体验 / User Experience
- **界面设计**: 改进用户界面
- **交互优化**: 简化操作流程
- **可访问性**: 提高软件可访问性
- **用户反馈**: 收集和分析用户需求

### 📚 文档和教程 / Documentation and Tutorials
- **使用教程**: 创建视频教程
- **最佳实践**: 分享使用经验
- **API文档**: 完善开发者文档
- **多语言**: 翻译文档到其他语言

### 🧪 测试和质量 / Testing and Quality
- **自动化测试**: 增加测试覆盖率
- **性能测试**: 建立性能基准
- **兼容性测试**: 测试不同环境
- **用户测试**: 收集用户使用反馈

## 🏆 贡献者认可 / Contributor Recognition

我们重视每一个贡献：

- **代码贡献者**: 在README中列出
- **文档贡献者**: 在文档中署名
- **问题报告者**: 在Issue中感谢
- **建议提供者**: 在功能实现时致谢

## 📞 联系方式 / Contact

如有任何问题，请通过以下方式联系：

- **GitHub Issues**: [项目Issues页面](https://github.com/jyjzbk/copyexcelcell/issues)
- **GitHub Discussions**: [项目讨论页面](https://github.com/jyjzbk/copyexcelcell/discussions)
- **邮箱**: support@example.com

## 📜 行为准则 / Code of Conduct

### 我们的承诺 / Our Pledge

为了营造一个开放和友好的环境，我们承诺：

- 尊重所有贡献者，无论其经验水平
- 欢迎建设性的反馈和批评
- 专注于对社区最有利的事情
- 对其他社区成员表现出同理心

### 我们的标准 / Our Standards

**积极行为包括** / Positive behaviors include:
- 使用友好和包容的语言
- 尊重不同的观点和经验
- 优雅地接受建设性批评
- 专注于对社区最有利的事情
- 对其他社区成员表现出同理心

**不可接受的行为包括** / Unacceptable behaviors include:
- 使用性别化语言或图像
- 恶意评论或人身攻击
- 公开或私下骚扰
- 未经许可发布他人私人信息
- 其他在专业环境中不当的行为

## 🙏 致谢 / Acknowledgments

感谢所有为项目做出贡献的人：

- 代码贡献者
- 文档编写者
- 问题报告者
- 功能建议者
- 测试用户

您的贡献让这个项目变得更好！

Your contributions make this project better!

---

*最后更新 / Last Updated: 2024-08-11*
