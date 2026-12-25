/**
 * ===== 菜单数据文件 menu-data.js =====
 *
 * 更新方式：
 *   方式1（推荐）：运行 python convert-excel.py <Excel文件路径>
 *       例：python convert-excel.py 商品+套餐导出文件.xlsx
 *       会自动读取 Excel 并重新生成此文件
 *
 *   方式2（手动）：直接编辑此文件中的 MENU 数组
 *
 * 数据格式说明：
 *   MENU = [
 *     {
 *       id:    "cat1",              // 分类ID（固定，勿改）
 *       name:  "招牌牛肉粉面",        // 分类名称
 *       items: [
 *         {
 *           id:    "p1101",         // 商品ID（格式 p + 分类号 + 序号）
 *           name:  "招牌红烧牛肉粉",  // 商品名称
 *           price: 25.0,             // 基础价格（元）
 *           desc:  "描述文字",       // 商品描述
 *           tags:  ["微辣"],         // 标签数组
 *           img:   "https://...",   // 商品图片URL
 *           opts:  [                 // 选项组（可选）
 *             {
 *               g:    "粉面主食",    // 选项组名称
 *               req:  true,          // 是否必选
 *               opts: ["圆粉","扁粉"] // 可选项
 *             }
 *           ],
 *           specs: []                // 规格信息（可选）
 *         }
 *       ]
 *     }
 *   ]
 *
 * 注意：以下分类ID与餐盒逻辑绑定，修改后需同步调整 index.html：
 *   cat1  -> 招牌牛肉粉（干湿分离盒 2元）
 *   cat2  -> 招牌牛肉面（品牌餐盒 1元）
 *   cat5  -> 鲜鱼汤-现炒码子粉（码子粉干湿分离 2.5元）
 *   cat6  -> 汉川特色掺汤（品牌餐盒 1元）
 *   cat7  -> 海鲜粥（品牌餐盒 1元）
 *   cat8  -> 新品专区（品牌餐盒 1元）
 *   cat9  -> 鲜货现炒码子（品牌餐盒 1元）
 *   cat10 -> 特色炖锅（炖锅打包盒 2元）
 *   cat11 -> 鲜货炭火烧烤（打包带走 免费）
 *   cat12 -> 时令鲜汤（品牌餐盒 1元）
 *   cat13 -> 卤菜凉菜（码子方盒 0.5元）
 *   cat14 -> 炒粉炒面炒饭炒豆丝（品牌餐盒 1元）
 *   cat3/cat4/cat15/cat16（小吃、饮品、主食、酒水）-> 无默认餐盒
 */

const MENU = [
  {
    "id": "cat1",
    "name": "招牌牛肉粉",
    "items": [
      {
        "id": "p101",
        "name": "招牌秘制牛肉粉",
        "price": 19.0,
        "desc": "汤醇肉香、温和适口，老少皆宜",
        "tags": [
          "招牌必点"
        ],
        "img": "https://s.koubei.com/bt7EsXSj77MH5JjxMKMGwC6CeWx6AB2f.png",
        "opts": [
          {
            "g": "粉面主食",
            "req": true,
            "opts": [
              "湖南宽粉",
              "鲜圆粉",
              "手工细面",
              "手工扁面",
              "碱面",
              "豆丝"
            ]
          },
          {
            "g": "温馨提示",
            "req": true,
            "opts": [
              "堂食",
              "【打包】品牌餐盒",
              "【打包】干湿分离打包盒",
              "其他需求请备注"
            ]
          },
          {
            "g": "加码小吃",
            "req": false,
            "opts": [
              "卤干子/块",
              "加-卤蛋/枚",
              "加-海带结2个",
              "卤藕/串",
              "卤肉肠/根（黑胡椒味）",
              "卤肉肠/根（原味）",
              "卤鸡腿",
              "加-卤鸡爪/只",
              "牛肉丸/串"
            ]
          }
        ],
        "specs": [
          {
            "name": "标准",
            "price": 25.0
          },
          {
            "name": "小份",
            "price": 19.0
          }
        ]
      },
      {
        "id": "p102",
        "name": "香辣牛蹄筋粉",
        "price": 19.0,
        "desc": "蹄筋醇厚饱满、香辣浓郁，风味十足",
        "tags": [],
        "img": "https://s.koubei.com/kyHtdQfcz5twatwxbk3GHia5AeNRwE4y.jpg",
        "opts": [
          {
            "g": "粉面主食",
            "req": true,
            "opts": [
              "湖南宽粉",
              "鲜圆粉",
              "手工细面",
              "手工扁面",
              "碱面",
              "豆丝"
            ]
          },
          {
            "g": "温馨提示",
            "req": true,
            "opts": [
              "堂食",
              "【打包】品牌餐盒",
              "【打包】干湿分离打包盒",
              "其他需求请备注"
            ]
          },
          {
            "g": "加码小吃",
            "req": false,
            "opts": [
              "卤干子/块",
              "加-卤蛋/枚",
              "加-海带结2个",
              "卤藕/串",
              "卤肉肠/根（原味）",
              "卤肉肠/根（黑胡椒味）",
              "卤鸡腿",
              "加-卤鸡爪/只",
              "牛肉丸/串"
            ]
          }
        ],
        "specs": [
          {
            "name": "标准",
            "price": 25.0
          },
          {
            "name": "小份",
            "price": 19.0
          }
        ]
      },
      {
        "id": "p103",
        "name": "津市麻辣牛肉粉",
        "price": 28.0,
        "desc": "牛肉干香麻辣，津市本源特色风味，地道够味",
        "tags": [
          "麻辣"
        ],
        "img": "https://s.koubei.com/W42HtDx4ADJnpFQwnMQsYHYJT7nxhC2Q.jpg",
        "opts": [
          {
            "g": "粉面主食",
            "req": true,
            "opts": [
              "湖南宽粉",
              "鲜圆粉",
              "手工细面",
              "手工扁面",
              "碱面",
              "豆丝"
            ]
          },
          {
            "g": "温馨提示",
            "req": true,
            "opts": [
              "堂食",
              "【打包】品牌餐盒",
              "【打包】干湿分离打包盒",
              "其他需求请备注"
            ]
          },
          {
            "g": "加码小吃",
            "req": false,
            "opts": [
              "卤干子/块",
              "加-卤蛋/枚",
              "加-海带结2个",
              "卤藕/串",
              "卤肉肠/根（原味）",
              "卤肉肠/根（黑胡椒味）",
              "卤鸡腿",
              "加-卤鸡爪/只",
              "牛肉丸/串"
            ]
          }
        ]
      },
      {
        "id": "p104",
        "name": "热干面",
        "price": 6.0,
        "desc": "默认微辣",
        "tags": [
          "做法原因不可续面"
        ],
        "img": "https://s.koubei.com/sXc7jKC4jk6emxs2SJyWRZCdWWmrx7mr.jpg",
        "opts": [
          {
            "g": "粉面主食",
            "req": true,
            "opts": [
              "热干面",
              "手工细面",
              "手工扁面",
              "湖南宽粉",
              "鲜圆粉"
            ]
          },
          {
            "g": "温馨提示",
            "req": false,
            "opts": [
              "堂食",
              "【打包】品牌餐盒"
            ]
          }
        ],
        "specs": [
          {
            "name": "原味热干面",
            "price": 6.0
          },
          {
            "name": "秘制牛肉热干面",
            "price": 25.0
          }
        ]
      },
      {
        "id": "p105",
        "name": "素粉面",
        "price": 6.0,
        "desc": "原汤清鲜，粉面爽滑",
        "tags": [],
        "img": "https://s.koubei.com/TMmRwHsz3Ac5bRHGnQ5Q7DfSDAQ3XWJs.png",
        "opts": [
          {
            "g": "辣度",
            "req": true,
            "opts": [
              "牛清汤（不辣）",
              "秘制汤（微辣）"
            ]
          },
          {
            "g": "粉面主食",
            "req": true,
            "opts": [
              "湖南宽粉",
              "鲜圆粉",
              "碱面",
              "手工细面",
              "手工扁面",
              "豆丝"
            ]
          },
          {
            "g": "温馨提示",
            "req": true,
            "opts": [
              "堂食",
              "【打包】品牌餐盒",
              "【打包】干湿分离打包盒",
              "其他需求请备注"
            ]
          }
        ]
      },
      {
        "id": "p106",
        "name": "加码",
        "price": 6.0,
        "desc": "",
        "tags": [],
        "img": "https://s.koubei.com/dt3GFk3F2AyjADRDyB7CbJxjQP4BaFj2.jpg",
        "opts": [
          {
            "g": "温馨提示",
            "req": true,
            "opts": [
              "堂食",
              "【打包】品牌餐盒（小）"
            ]
          }
        ],
        "specs": [
          {
            "name": "秘制牛肉-加码",
            "price": 18.0
          },
          {
            "name": "香辣牛蹄筋-加码",
            "price": 18.0
          },
          {
            "name": "麻辣牛肉-加码",
            "price": 22.0
          },
          {
            "name": "杂酱-加码",
            "price": 6.0
          }
        ]
      }
    ]
  },
  {
    "id": "cat2",
    "name": "特色小吃",
    "items": [
      {
        "id": "p201",
        "name": "热卤小吃",
        "price": 2.0,
        "desc": "文火慢卤小吃，咸香入味",
        "tags": [],
        "img": "https://s.koubei.com/MMkdexmDBxQya46jm5FyhPHJb5Es6ctc.jpg",
        "specs": [
          {
            "name": "卤蛋/枚",
            "price": 3.0
          },
          {
            "name": "卤干子/块",
            "price": 2.0
          },
          {
            "name": "卤海带结2个",
            "price": 3.0
          },
          {
            "name": "卤鸡腿/个",
            "price": 6.0
          },
          {
            "name": "卤鸡爪/只",
            "price": 6.0
          },
          {
            "name": "卤肉肠/根（原味）",
            "price": 5.0
          },
          {
            "name": "牛肉丸/串",
            "price": 6.0
          },
          {
            "name": "卤藕/串",
            "price": 4.0
          },
          {
            "name": "卤肉肠/根（黑胡椒味）",
            "price": 5.0
          },
          {
            "name": "翅尖/3个",
            "price": 2.0
          }
        ]
      },
      {
        "id": "p202",
        "name": "湖南津市特色麻辣牛肉",
        "price": 39.0,
        "desc": "湖南特色风味，干香麻辣，嚼劲十足",
        "tags": [],
        "img": "https://s.koubei.com/RNXP5WMN4ZKDdpt3pntEcnfyNHPSKDiT.png",
        "opts": [
          {
            "g": "辣度",
            "req": false,
            "opts": [
              "麻辣"
            ]
          }
        ],
        "specs": [
          {
            "name": "小份",
            "price": 39.0
          },
          {
            "name": "大份",
            "price": 78.0
          }
        ]
      }
    ]
  },
  {
    "id": "cat3",
    "name": "鲜鱼汤-现炒码子粉",
    "items": [
      {
        "id": "p301",
        "name": "鲜鱼汤-现炒码子粉",
        "price": 24.0,
        "desc": "阳雀湖辣椒爆香提鲜，鲜熬鱼汤配上爽滑米粉，鲜辣交融、一口入魂",
        "tags": [
          "阳雀湖辣椒"
        ],
        "img": "https://s.koubei.com/JipKBhB4Q8KWhEFTbchj8As8ed2F8S4e.png",
        "opts": [
          {
            "g": "粉面主食",
            "req": true,
            "opts": [
              "湖南宽粉",
              "鲜圆粉",
              "手工细面",
              "手工扁面",
              "碱面",
              "豆丝"
            ]
          },
          {
            "g": "辣度",
            "req": true,
            "opts": [
              "正常做法",
              "不要辣",
              "其他需求请备注"
            ]
          },
          {
            "g": "温馨提示",
            "req": true,
            "opts": [
              "堂食",
              "【打包】品牌餐盒",
              "【打包】干湿分离打包盒",
              "其他需求请备注"
            ]
          }
        ],
        "specs": [
          {
            "name": "财鱼",
            "price": 28.0
          },
          {
            "name": "瘦肉",
            "price": 24.0
          },
          {
            "name": "牛肉",
            "price": 32.0
          }
        ]
      }
    ]
  },
  {
    "id": "cat4",
    "name": "汉川掺汤",
    "items": [
      {
        "id": "p401",
        "name": "汉川掺汤",
        "price": 18.0,
        "desc": "汉川掺汤精选鲜嫩瘦肉，以滚烫高汤快速汆熟，佐以足量黑胡椒，肉香醇厚，暖胃饱腹",
        "tags": [
          "做法原因不可续",
          "黑胡椒"
        ],
        "img": "https://s.koubei.com/db2dwRprsYWmCfCRi57cJRdPeY7JJBJM.jpeg",
        "opts": [
          {
            "g": "粉面主食",
            "req": true,
            "opts": [
              "湖南宽粉",
              "豆丝",
              "苕粉"
            ]
          },
          {
            "g": "温馨提示",
            "req": false,
            "opts": [
              "堂食",
              "【打包】品牌餐盒",
              "【打包】干湿分离打包盒",
              "其他需求请备注"
            ]
          }
        ],
        "specs": [
          {
            "name": "瘦肉",
            "price": 18.0
          },
          {
            "name": "猪肝",
            "price": 18.0
          },
          {
            "name": "瘦肉猪肝",
            "price": 24.0
          },
          {
            "name": "财鱼",
            "price": 24.0
          },
          {
            "name": "牛肉",
            "price": 32.0
          }
        ]
      }
    ]
  },
  {
    "id": "cat5",
    "name": "手工饮品",
    "items": [
      {
        "id": "p501",
        "name": "手工饮品",
        "price": 5.0,
        "desc": "清凉解暑，甜度适中",
        "tags": [],
        "img": "https://s.koubei.com/jc3HCHktyEkCXb3EZNGQCfFWQAeiRYDT.jpg",
        "specs": [
          {
            "name": "绿豆汤",
            "price": 5.0
          },
          {
            "name": "桂花蜜豆花",
            "price": 6.0
          },
          {
            "name": "木薯糖水",
            "price": 6.0
          },
          {
            "name": "桂花米酒汤圆",
            "price": 6.0
          },
          {
            "name": "姜丝红枣汤圆",
            "price": 6.0
          }
        ]
      },
      {
        "id": "p502",
        "name": "桂圆莲子百合汤",
        "price": 12.0,
        "desc": "桂圆清甜、莲子粉糯、百合软润，慢炖成清亮甜汤，温润顺口",
        "tags": [],
        "img": "https://s.koubei.com/yY384acAhzARCateNTncPK473AYhR8Dx.jpg"
      }
    ]
  },
  {
    "id": "cat6",
    "name": "现炒码子 （配粉、面、饭）",
    "items": [
      {
        "id": "p601",
        "name": "现炒码子-猪肉类",
        "price": 18.0,
        "desc": "",
        "tags": [],
        "img": "https://s.koubei.com/cTfFiQx2Z2r3HrQxTkyJ3Bafy3mG7AQf.jpg",
        "opts": [
          {
            "g": "现炒码子主食",
            "req": true,
            "opts": [
              "不要主食",
              "配-米饭",
              "配-湖南宽粉",
              "配-鲜圆粉",
              "配-碱面",
              "配-手工细面",
              "配-手工扁面",
              "配-豆丝",
              "配-白米粥"
            ]
          },
          {
            "g": "温馨提示",
            "req": true,
            "opts": [
              "堂食",
              "【打包】品牌餐盒",
              "【打包】干湿分离打包盒",
              "【打包】码子方盒（不要主食选我）"
            ]
          }
        ],
        "specs": [
          {
            "name": "香干回锅肉",
            "price": 22.0
          },
          {
            "name": "樟树港辣椒炒肉",
            "price": 28.0
          },
          {
            "name": "青椒肉丝",
            "price": 18.0
          },
          {
            "name": "洋葱肉丝",
            "price": 18.0
          },
          {
            "name": "榨菜肉丝",
            "price": 18.0
          },
          {
            "name": "鱼香肉丝",
            "price": 24.0
          },
          {
            "name": "回锅肉炒卤藕",
            "price": 22.0
          },
          {
            "name": "爆炒顺风",
            "price": 24.0
          },
          {
            "name": "爆炒猪肝",
            "price": 18.0
          },
          {
            "name": "红烧蹄膀",
            "price": 22.0
          },
          {
            "name": "农家一碗香",
            "price": 22.0
          }
        ]
      },
      {
        "id": "p602",
        "name": "现炒码子-牛肉类",
        "price": 28.0,
        "desc": "",
        "tags": [],
        "img": "https://s.koubei.com/Ck3FPPsBSQQFzFt8MYQBwPkQx6AcjSdm.jpg",
        "opts": [
          {
            "g": "现炒码子主食",
            "req": true,
            "opts": [
              "不要主食",
              "配-米饭",
              "配-湖南宽粉",
              "配-鲜圆粉",
              "配-碱面",
              "配-手工细面",
              "配-手工扁面",
              "配-豆丝",
              "配-白米粥"
            ]
          },
          {
            "g": "温馨提示",
            "req": true,
            "opts": [
              "堂食",
              "【打包】品牌餐盒",
              "【打包】干湿分离打包盒",
              "【打包】码子方盒（不要主食选我）"
            ]
          }
        ],
        "specs": [
          {
            "name": "酸萝卜炒牛肉",
            "price": 32.0
          },
          {
            "name": "卤藕炒回锅牛肉",
            "price": 32.0
          },
          {
            "name": "爆炒筋头巴脑",
            "price": 28.0
          },
          {
            "name": "鲜牛肉炒樟树港辣椒",
            "price": 32.0
          },
          {
            "name": "回锅牛肉",
            "price": 32.0
          },
          {
            "name": "四季豆炒牛肚",
            "price": 28.0
          },
          {
            "name": "小炒黄牛肉",
            "price": 35.0
          }
        ]
      },
      {
        "id": "p603",
        "name": "现炒码子-鱼鲜禽蛋类",
        "price": 15.0,
        "desc": "",
        "tags": [],
        "img": "https://s.koubei.com/z4nMH3K4KSYYrsEbSRN46HJN8HyksKid.jpg",
        "opts": [
          {
            "g": "现炒码子主食",
            "req": true,
            "opts": [
              "不要主食",
              "配-米饭",
              "配-湖南宽粉",
              "配-鲜圆粉",
              "配-碱面",
              "配-手工细面",
              "配-手工扁面",
              "配-豆丝",
              "配-白米粥"
            ]
          },
          {
            "g": "温馨提示",
            "req": true,
            "opts": [
              "堂食",
              "【打包】品牌餐盒",
              "【打包】干湿分离打包盒",
              "【打包】码子方盒（不要主食选我）"
            ]
          }
        ],
        "specs": [
          {
            "name": "爆炒财鱼片",
            "price": 28.0
          },
          {
            "name": "番茄炒蛋",
            "price": 15.0
          }
        ]
      },
      {
        "id": "p604",
        "name": "现炒码子-腊货类",
        "price": 24.0,
        "desc": "",
        "tags": [],
        "img": "https://s.koubei.com/twPptXDtMKfFtiYabHr6J4fQX3GmsYRP.jpg",
        "opts": [
          {
            "g": "现炒码子主食",
            "req": true,
            "opts": [
              "不要主食",
              "配-米饭",
              "配-湖南宽粉",
              "配-鲜圆粉",
              "配-碱面",
              "配-手工细面",
              "配-手工扁面",
              "配-豆丝",
              "配-白米粥"
            ]
          },
          {
            "g": "温馨提示",
            "req": true,
            "opts": [
              "堂食",
              "【打包】品牌餐盒",
              "【打包】干湿分离打包盒",
              "【打包】码子方盒（不要主食选我）"
            ]
          }
        ],
        "specs": [
          {
            "name": "腊肉炒泥蒿",
            "price": 28.0
          },
          {
            "name": "腊肉炒菜苔",
            "price": 28.0
          },
          {
            "name": "泥蒿炒腊肠",
            "price": 26.0
          },
          {
            "name": "儿菜炒腊肉",
            "price": 26.0
          },
          {
            "name": "四季豆炒腊肠",
            "price": 24.0
          }
        ]
      },
      {
        "id": "p605",
        "name": "现炒码子-时蔬类",
        "price": 12.0,
        "desc": "",
        "tags": [],
        "img": "https://s.koubei.com/JitWsrPrCfsSMc4RCz2pmn8j3JbyEzBZ.jpg",
        "opts": [
          {
            "g": "现炒码子主食",
            "req": true,
            "opts": [
              "不要主食",
              "配-米饭",
              "配-湖南宽粉",
              "配-鲜圆粉",
              "配-碱面",
              "配-手工细面",
              "配-手工扁面",
              "配-豆丝",
              "配-白米粥"
            ]
          },
          {
            "g": "温馨提示",
            "req": true,
            "opts": [
              "堂食",
              "【打包】品牌餐盒",
              "【打包】干湿分离打包盒",
              "【打包】码子方盒（不要主食选我）"
            ]
          }
        ],
        "specs": [
          {
            "name": "爆炒阳雀湖甘蓝（农博会金奖）",
            "price": 15.0
          },
          {
            "name": "素炒小白菜",
            "price": 12.0
          },
          {
            "name": "清炒菜苔",
            "price": 15.0
          },
          {
            "name": "酸辣菜苔",
            "price": 15.0
          },
          {
            "name": "清炒泥蒿",
            "price": 18.0
          },
          {
            "name": "肉沫茄子",
            "price": 18.0
          },
          {
            "name": "青椒煎茄子",
            "price": 18.0
          }
        ]
      }
    ]
  },
  {
    "id": "cat7",
    "name": "时令鲜汤",
    "items": [
      {
        "id": "p701",
        "name": "时令鲜汤/标准份",
        "price": 15.0,
        "desc": "",
        "tags": [],
        "img": "https://s.koubei.com/jHK6DrXeWbMxYaJM2sAe73bWNQkzRhx6.png",
        "opts": [
          {
            "g": "温馨提示",
            "req": true,
            "opts": [
              "堂食",
              "【打包】品牌餐盒",
              "其他需求请备注"
            ]
          }
        ],
        "specs": [
          {
            "name": "财鱼皮蛋豆腐汤",
            "price": 24.0
          },
          {
            "name": "番茄蛋汤",
            "price": 15.0
          },
          {
            "name": "番茄肉片蛋汤",
            "price": 22.0
          },
          {
            "name": "排骨藕汤",
            "price": 22.0
          }
        ]
      },
      {
        "id": "p702",
        "name": "排骨藕汤/单人份",
        "price": 12.0,
        "desc": "排骨软烂，莲藕软糯，汤鲜味浓",
        "tags": [
          "咸鲜",
          "黑胡椒"
        ],
        "img": "https://s.koubei.com/zFMYpRFaPaYDThaKj4BT3fiKS4BzzPER.png",
        "opts": [
          {
            "g": "温馨提示",
            "req": true,
            "opts": [
              "堂食",
              "其他需求请备注",
              "【打包】品牌餐盒（小）"
            ]
          }
        ]
      },
      {
        "id": "p703",
        "name": "冬瓜虾皮肉片汤/单人份",
        "price": 3.0,
        "desc": "冬瓜清爽、肉片滑嫩、虾皮增鲜，汤清暖胃。",
        "tags": [
          "不可续"
        ],
        "img": "https://s.koubei.com/WrTwZS37WzADZ8k4CfZ5ZWGedp5Srych.jpg",
        "opts": [
          {
            "g": "温馨提示",
            "req": true,
            "opts": [
              "堂食",
              "【打包】品牌餐盒（小）",
              "其他需求请备注"
            ]
          }
        ]
      }
    ]
  },
  {
    "id": "cat8",
    "name": "鲜货炭火烧烤",
    "items": [
      {
        "id": "p801",
        "name": "原味猪肉串",
        "price": 3.0,
        "desc": "鲜肉现穿，清淡原味，肉汁丰富",
        "tags": [],
        "img": "https://s.koubei.com/MxGXwezReC3DBd5iBDQbG8Ecd78pwjkx.png",
        "opts": [
          {
            "g": "辣度",
            "req": true,
            "opts": [
              "微辣",
              "中辣",
              "特辣",
              "不要辣"
            ]
          },
          {
            "g": "小吃做法",
            "req": false,
            "opts": [
              "打包带走",
              "不要葱花"
            ]
          }
        ],
        "minQty": 5,
        "unit": "串"
      },
      {
        "id": "p802",
        "name": "安格斯牛肋条",
        "price": 5.0,
        "desc": "鲜牛肉肉质细嫩带微脆筋，烤后多汁，孜然肉香浓郁",
        "tags": [],
        "img": "https://s.koubei.com/FXSdHTrrPWNGTbRK7CrkmPZSRaStChHf.png",
        "opts": [
          {
            "g": "辣度",
            "req": true,
            "opts": [
              "微辣",
              "中辣",
              "特辣",
              "不要辣"
            ]
          },
          {
            "g": "小吃做法",
            "req": false,
            "opts": [
              "打包带走",
              "不要葱花"
            ]
          }
        ],
        "minQty": 3,
        "unit": "串"
      },
      {
        "id": "p803",
        "name": "秘制羊肉串",
        "price": 5.0,
        "desc": "精选羊排肉，肥瘦相间，焦嫩多汁",
        "tags": [],
        "img": "https://s.koubei.com/nQJNQfCkjEFGwDDfcfm2iR7NZrnX7YBY.png",
        "opts": [
          {
            "g": "辣度",
            "req": true,
            "opts": [
              "微辣",
              "中辣",
              "特辣",
              "不要辣"
            ]
          },
          {
            "g": "小吃做法",
            "req": false,
            "opts": [
              "打包带走",
              "不要葱花"
            ]
          }
        ],
        "minQty": 3,
        "unit": "串"
      },
      {
        "id": "p804",
        "name": "猪脆骨",
        "price": 3.0,
        "desc": "脆嫩有嚼劲，烧烤风味十足，默认微辣",
        "tags": [],
        "img": "https://s.koubei.com/W5wfFHbE8tAXnWdejF4QejNnWnRc84AS.png",
        "opts": [
          {
            "g": "辣度",
            "req": true,
            "opts": [
              "微辣",
              "中辣",
              "特辣",
              "不要辣"
            ]
          },
          {
            "g": "小吃做法",
            "req": false,
            "opts": [
              "打包带走",
              "不要葱花"
            ]
          }
        ],
        "minQty": 3,
        "unit": "串"
      },
      {
        "id": "p805",
        "name": "王中王火腿肠",
        "price": 5.0,
        "desc": "外焦里嫩，经典烧烤风味，默认微辣",
        "tags": [],
        "img": "https://s.koubei.com/bhxC77G7GMcQKSNXiG8Tr7E4GkasDrd2.jpg",
        "opts": [
          {
            "g": "辣度",
            "req": true,
            "opts": [
              "微辣",
              "中辣",
              "特辣",
              "不要辣"
            ]
          },
          {
            "g": "小吃做法",
            "req": false,
            "opts": [
              "打包带走",
              "不要葱花"
            ]
          }
        ],
        "minQty": 2,
        "unit": "串"
      },
      {
        "id": "p806",
        "name": "西葫芦",
        "price": 4.0,
        "desc": "烤后清甜，软嫩多汁，清爽解腻",
        "tags": [],
        "img": "https://s.koubei.com/RG8Xkp5ynEKn6mWEcCmCyhEBr6XjzS6T.png",
        "opts": [
          {
            "g": "辣度",
            "req": true,
            "opts": [
              "微辣",
              "中辣",
              "特辣",
              "不要辣"
            ]
          },
          {
            "g": "小吃做法",
            "req": false,
            "opts": [
              "打包带走",
              "不要葱花"
            ]
          }
        ],
        "minQty": 2,
        "unit": "串"
      },
      {
        "id": "p807",
        "name": "糯筋子",
        "price": 3.0,
        "desc": "猪肉鲜香嫩口，现点现烤，默认微辣",
        "tags": [],
        "img": "https://s.koubei.com/aiK2yErJNHewmhTdaXDGitiGspBTtSbY.png",
        "opts": [
          {
            "g": "辣度",
            "req": true,
            "opts": [
              "微辣",
              "中辣",
              "特辣",
              "不要辣"
            ]
          },
          {
            "g": "小吃做法",
            "req": false,
            "opts": [
              "打包带走",
              "不要葱花"
            ]
          }
        ],
        "minQty": 3,
        "unit": "串"
      },
      {
        "id": "p808",
        "name": "香蕉吐司",
        "price": 8.0,
        "desc": "外酥内软，老少皆宜，微甜",
        "tags": [
          "咸甜"
        ],
        "img": "https://s.koubei.com/fG7tmp54KtBC7si8Atp8XBH2nAkWRpYE.jpg",
        "opts": [
          {
            "g": "小吃做法",
            "req": false,
            "opts": [
              "打包带走",
              "不要葱花"
            ]
          }
        ]
      }
    ]
  },
  {
    "id": "cat9",
    "name": "凉菜卤菜",
    "items": [
      {
        "id": "p901",
        "name": "凉菜卤菜",
        "price": 8.0,
        "desc": "",
        "tags": [],
        "img": "https://s.koubei.com/3FwzNptaEyW3j26fbewEkiRdcRB7HKA2.jpg",
        "opts": [
          {
            "g": "温馨提示",
            "req": true,
            "opts": [
              "堂食",
              "【打包】码子方盒",
              "其他需求请备注"
            ]
          }
        ],
        "specs": [
          {
            "name": "卤牛肉",
            "price": 24.0
          },
          {
            "name": "卤顺风",
            "price": 18.0
          },
          {
            "name": "皮蛋拌豆腐",
            "price": 12.0
          },
          {
            "name": "凉拌黄瓜",
            "price": 8.0
          },
          {
            "name": "卤藕",
            "price": 12.0
          },
          {
            "name": "卤拼盘",
            "price": 28.0
          }
        ]
      }
    ]
  },
  {
    "id": "cat10",
    "name": "炒粉、炒面、炒饭、炒豆丝",
    "items": [
      {
        "id": "p1001",
        "name": "炒粉面饭类",
        "price": 16.0,
        "desc": "",
        "tags": [
          "做法原因不可续加"
        ],
        "img": "https://s.koubei.com/JM7W5sBTtbrMdM2pBT4RRnyttRHkDihP.jpg",
        "opts": [
          {
            "g": "粉面主食",
            "req": true,
            "opts": [
              "湖南宽粉",
              "碱面",
              "豆丝",
              "粉面混炒",
              "炒饭"
            ]
          },
          {
            "g": "炒粉面饭做法",
            "req": false,
            "opts": [
              "额外加一个鸡蛋炒",
              "不要葱花",
              "不要豆芽",
              "不要酸豆角",
              "不要辣"
            ]
          },
          {
            "g": "温馨提示",
            "req": true,
            "opts": [
              "堂食",
              "【打包】品牌餐盒",
              "其他需求请备注"
            ]
          }
        ],
        "specs": [
          {
            "name": "鲜猪肉",
            "price": 18.0
          },
          {
            "name": "鸡蛋火腿",
            "price": 16.0
          },
          {
            "name": "鲜牛肉",
            "price": 32.0
          },
          {
            "name": "卤牛肉",
            "price": 32.0
          },
          {
            "name": "卤顺风",
            "price": 24.0
          },
          {
            "name": "腊肠",
            "price": 24.0
          },
          {
            "name": "腊肉",
            "price": 24.0
          },
          {
            "name": "回锅肉",
            "price": 24.0
          }
        ]
      }
    ]
  },
  {
    "id": "cat11",
    "name": "湖南特色炖锅",
    "items": [
      {
        "id": "p1101",
        "name": "特色牛杂炖粉",
        "price": 68.0,
        "desc": "新鲜牛肉、牛肚、牛筋、牛肠、牛黄喉配秘制锅底，细火慢炖，辣滚香鲜，汤醇味厚；汤汁通过高温融入米粉，入口软烂适中，咸淡适宜",
        "tags": [],
        "img": "https://s.koubei.com/EcWt3SsT6NzeZ3y2kbm2HSbM5XR6pDcm.png",
        "opts": [
          {
            "g": "辣度",
            "req": true,
            "opts": [
              "微辣",
              "中辣",
              "不要辣"
            ]
          },
          {
            "g": "粉面主食",
            "req": true,
            "opts": [
              "鲜圆粉",
              "湖南宽粉"
            ]
          },
          {
            "g": "炖锅加码",
            "req": false,
            "opts": [
              "加码-小份牛杂",
              "加码-中份牛杂",
              "加码-大份牛杂"
            ]
          }
        ],
        "specs": [
          {
            "name": "小锅",
            "price": 68.0
          },
          {
            "name": "中锅",
            "price": 98.0
          },
          {
            "name": "大锅",
            "price": 128.0
          }
        ]
      },
      {
        "id": "p1102",
        "name": "光头粉（只能搭配炖锅下单）",
        "price": 5.0,
        "desc": "",
        "tags": [],
        "img": "https://s.koubei.com/EFJcCpm3bc7ZCb7RKXFZPx37FfXaKbBD.jpg",
        "opts": [
          {
            "g": "粉面主食",
            "req": true,
            "opts": [
              "鲜圆粉",
              "湖南宽粉"
            ]
          }
        ]
      },
      {
        "id": "p1103",
        "name": "时蔬拼盘（配炖锅下单）",
        "price": 18.0,
        "desc": "",
        "tags": [],
        "img": "https://s.koubei.com/6RHfYsZYiz4MhXG7Yp8YBtrA5fwQPSFd.jpg"
      }
    ]
  },
  {
    "id": "cat12",
    "name": "主食",
    "items": [
      {
        "id": "p1201",
        "name": "五常大米饭",
        "price": 3.0,
        "desc": "五常大米蒸制，米香软糯",
        "tags": [],
        "img": "https://s.koubei.com/QYcs7KEs2sJTWEMdbX2F3EWPkBzbXeGA.jpg"
      }
    ]
  },
  {
    "id": "cat13",
    "name": "酒水饮料",
    "items": [
      {
        "id": "p1301",
        "name": "百岁山",
        "price": 3.0,
        "desc": "",
        "tags": [],
        "img": "https://s.koubei.com/GhFGsXA2yM6haCyXAWAGenYBRmbbM2Bf.jpg",
        "opts": [
          {
            "g": "温度",
            "req": false,
            "opts": [
              "常温",
              "冰"
            ]
          }
        ]
      },
      {
        "id": "p1302",
        "name": "罐装饮料",
        "price": 3.0,
        "desc": "",
        "tags": [],
        "img": "https://s.koubei.com/5bAGGFJXj5AdkEEk6RRzY8tyPyPn7H4t.jpg",
        "opts": [
          {
            "g": "温度",
            "req": false,
            "opts": [
              "常温",
              "冰"
            ]
          }
        ],
        "specs": [
          {
            "name": "可乐",
            "price": 3.0
          },
          {
            "name": "雪碧",
            "price": 3.0
          },
          {
            "name": "芬达",
            "price": 3.0
          },
          {
            "name": "椰树牌椰汁",
            "price": 6.0
          }
        ]
      },
      {
        "id": "p1303",
        "name": "奶制饮品",
        "price": 3.0,
        "desc": "",
        "tags": [],
        "img": "https://s.koubei.com/zTxmnEtsn5iQtrmHWXff25Fr6EZs6JbX.jpg",
        "opts": [
          {
            "g": "温度",
            "req": false,
            "opts": [
              "常温",
              "冰",
              "温热"
            ]
          }
        ],
        "specs": [
          {
            "name": "维他奶",
            "price": 4.0
          },
          {
            "name": "娃哈哈（小）",
            "price": 3.0
          },
          {
            "name": "娃哈哈（大）",
            "price": 7.0
          },
          {
            "name": "维维豆奶（原味）",
            "price": 5.0
          },
          {
            "name": "维维豆奶（绿豆味）",
            "price": 5.0
          }
        ]
      },
      {
        "id": "p1304",
        "name": "大窑汽水",
        "price": 6.0,
        "desc": "",
        "tags": [],
        "img": "https://s.koubei.com/hRiRXxzE8Zd5cdmRyYpTfKBf6wTCDJDM.jpg",
        "opts": [
          {
            "g": "温度",
            "req": false,
            "opts": [
              "常温",
              "冰"
            ]
          }
        ],
        "specs": [
          {
            "name": "大窑荔爱",
            "price": 6.0
          },
          {
            "name": "大窑橙诺",
            "price": 6.0
          },
          {
            "name": "大窑凤梨",
            "price": 6.0
          }
        ]
      }
    ]
  }
];
