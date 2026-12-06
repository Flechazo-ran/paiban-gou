---
abstract: |
  针对印刷品表面缺陷检测中漏检率高、调参依赖人工经验的问题，本文设计了一套基于机器视觉的检测流程。首先对采集的图像做灰度归一化和降噪，然后用轻量卷积网络提取特征，最后按加权得分判定缺陷等级。

  在自建数据集上的实验表明，所提方法的平均检测准确率达到 96.2%，比对比方法提高 3.5 个百分点，单张图像处理时间低于 40 ms，能够满足在线检测的节拍要求。
keywords: 印刷品；缺陷检测；机器视觉；轻量卷积网络
abstract_en: |
  To reduce the missed-detection rate and the dependence on manual tuning in surface defect inspection of printed products, a machine-vision pipeline is designed in this thesis. Images are normalized and denoised first, features are then extracted by a lightweight convolutional network, and the defect grade is finally decided by a weighted score.

  Experiments on a self-built dataset show that the average accuracy reaches 96.2%, which is 3.5 percentage points higher than the compared method, and the processing time per image is below 40 ms, which meets the takt time of online inspection.
keywords_en: printed products; defect detection; machine vision; lightweight CNN
lists: [figures, tables]
---

# 主要符号说明

| 符号 | 含义 | 单位 |
|---|---|---|
| $s_i$ | 第 $i$ 项检测得分 | 无 |
| $R$ | 召回率 | % |
| $N$ | 样本数量 | 个 |
| $P$ | 精确率 | % |

# 引言

## 研究背景

印刷品在生产过程中容易出现墨点、划痕、套印偏差等表面缺陷，传统的人工目检效率低，并且受检测人员状态影响较大[1]。随着机器视觉技术的发展，基于图像的自动检测逐渐成为主流[2,3]。

近年来，深度学习方法在缺陷检测任务中取得了明显进展[4-6]，但是模型体积较大，难以部署到产线工控机上[7]。

## 研究内容

本文的研究内容包括以下几个方面：

1. 图像预处理方法的设计，包括灰度归一化和降噪；
2. 轻量卷积网络的结构设计；
3. 加权得分判定规则的建立；
4. 在自建数据集上的实验验证。

### 技术路线

整体技术路线如[@fig:flow]所示。图中各模块的详细设计见第 2 章。

![整体技术路线](figures/fig-system.png){#fig:flow}

# 方法设计

## 图像预处理

设采集到的灰度图像为 $I$，其均值为 $\mu$，标准差为 $\sigma$，归一化后的图像记为 $\hat{I}$，则有

$$ \hat{I} = \frac{I - \mu}{\sigma} $$ {#eq:norm}

式中的统计量按单幅图像计算[8]。归一化之后再做中值滤波，滤波窗口取 $3 \times 3$。

## 缺陷判定

各项检测得分记为 $s_i$，权重记为 $\alpha_i$，综合得分由[@eq:score]给出：

$$
\mathrm{score} = \alpha_1 s_1 + \alpha_2 s_2 + \alpha_3 s_3 + \alpha_4 s_4 + \alpha_5 s_5 + \alpha_6 s_6 + \alpha_7 s_7 + \alpha_8 s_8 + \alpha_9 s_9 + \alpha_{10} s_{10}
$$ {#eq:score}

训练时的损失函数采用均方误差，见[@eq:mse]。

$$ L = \frac{1}{N}\sum_{i=1}^{N}\left(y_i - \hat{y}_i\right)^2 $$ {#eq:mse}

权重的取值由验证集上的网格搜索确定[9]。[@eq:norm]、[@eq:score]和[@eq:mse]分别对应预处理、判定和训练三个环节。

### 实现细节

网络在 PyTorch 框架下实现，优化器选用 Adam[10]，初始学习率为 0.001。需要说明的是，所有实验均在同一台工作站上完成[^hw]。

[^hw]: 工作站配置为 16 核 CPU、64 GB 内存和一块 24 GB 显存的 GPU。

# 实验与分析

## 数据集与评价指标

数据集共包含 4 200 张图像，按 7:2:1 划分为训练集、验证集和测试集，各类缺陷的数量见[@tbl:data]。

Table: 数据集中各类缺陷的数量 {#tbl:data}
| 缺陷类型 | 训练集 | 验证集 | 测试集 |
|---|---:|---:|---:|
| 墨点 | 980 | 280 | 140 |
| 划痕 | 1 120 | 320 | 160 |
| 套印偏差 | 840 | 240 | 120 |

评价指标采用精确率 $P$、召回率 $R$ 和二者的调和平均 $F_1$。

## 实验结果

各方法的对比结果见[@tbl:compare]，所提方法在准确率上优于其他方法[11]。

Table: 不同方法的检测结果对比 {#tbl:compare header=2}
| 方法 | 准确率/% | < | 耗时/ms |
|---|---|---|---|
| ^ | 平均 | 最低 | ^ |
| 传统阈值法 | 88.4 | 80.1 | 12 |
| 文献[12]方法 | 92.7 | 85.3 | 95 |
| 本文方法 | 96.2 | 91.0 | 38 |

典型样本的检测效果如[@fig:result]所示。

![典型样本的检测效果](figures/fig-result.png){#fig:result}

# 结论

本文设计了基于机器视觉的印刷品缺陷检测流程，实验结果表明该方法在准确率和速度上均满足在线检测的要求。后续工作将扩充缺陷类型，并研究模型在不同产线之间的迁移。

# 参考文献

[1] 张三, 李四. 印刷品质量检测技术综述[J]. 包装工程, 2020, 41(3): 1-9.
[2] 王五, 赵六. 基于机器视觉的表面缺陷检测研究进展[J]. 中国图象图形学报, 2019, 24(12): 2037-2052.
[3] Smith J, Brown K. A survey on visual inspection of printed materials[J]. Pattern Recognition, 2018, 80: 1-15.
[4] 刘洋. 深度学习在工业缺陷检测中的应用[D]. 北京: 北京印刷学院, 2021.
[5] He K, Zhang X, Ren S, et al. Deep residual learning for image recognition[C]//Proceedings of CVPR. Las Vegas: IEEE, 2016: 770-778.
[6] Howard A G, Zhu M, Chen B, et al. MobileNets: efficient convolutional neural networks for mobile vision applications[EB/OL]. (2017-04-17)[2026-11-01]. https://arxiv.org/abs/1704.04861.
[7] 陈明. 工业现场边缘计算平台的设计与实现[M]. 北京: 机械工业出版社, 2020: 45-67.
[8] 周杰. 数字图像处理[M]. 3 版. 北京: 电子工业出版社, 2017.
[9] Bergstra J, Bengio Y. Random search for hyper-parameter optimization[J]. Journal of Machine Learning Research, 2012, 13: 281-305.
[10] Kingma D P, Ba J. Adam: a method for stochastic optimization[C]//Proceedings of ICLR. San Diego, 2015.
[11] 孙强, 吴敏. 轻量网络在印刷缺陷检测中的对比研究[J]. 印刷与数字媒体技术研究, 2022, 3(1): 55-62.
[12] 郑伟. 印刷品表面缺陷的自动检测方法研究[D]. 上海: 上海理工大学, 2019.

# 附录A 网络结构参数

附录中给出轻量卷积网络各层的主要参数，详见[@tbl:layers]。

Table: 网络各层的主要参数 {#tbl:layers}
| 层 | 卷积核 | 输出通道 |
|---|---|---|
| Conv1 | $3 \times 3$ | 16 |
| Conv2 | $3 \times 3$ | 32 |
| Conv3 | $3 \times 3$ | 64 |

# 致谢

感谢导师在课题研究和论文写作过程中给予的悉心指导，感谢实验室同学在数据采集和实验中提供的帮助，感谢家人一直以来的支持。
