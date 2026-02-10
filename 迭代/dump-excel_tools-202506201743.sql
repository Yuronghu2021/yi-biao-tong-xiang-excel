-- MySQL dump 10.13  Distrib 5.7.27, for Win64 (x86_64)
--
-- Host: 10.94.187.220    Database: excel_tools
-- ------------------------------------------------------
-- Server version	5.7.39-log

/*!40101 SET @OLD_CHARACTER_SET_CLIENT=@@CHARACTER_SET_CLIENT */;
/*!40101 SET @OLD_CHARACTER_SET_RESULTS=@@CHARACTER_SET_RESULTS */;
/*!40101 SET @OLD_COLLATION_CONNECTION=@@COLLATION_CONNECTION */;
/*!40101 SET NAMES utf8 */;
/*!40103 SET @OLD_TIME_ZONE=@@TIME_ZONE */;
/*!40103 SET TIME_ZONE='+00:00' */;
/*!40014 SET @OLD_UNIQUE_CHECKS=@@UNIQUE_CHECKS, UNIQUE_CHECKS=0 */;
/*!40014 SET @OLD_FOREIGN_KEY_CHECKS=@@FOREIGN_KEY_CHECKS, FOREIGN_KEY_CHECKS=0 */;
/*!40101 SET @OLD_SQL_MODE=@@SQL_MODE, SQL_MODE='NO_AUTO_VALUE_ON_ZERO' */;
/*!40111 SET @OLD_SQL_NOTES=@@SQL_NOTES, SQL_NOTES=0 */;

--
-- Table structure for table `administrative_divisions`
--

DROP TABLE IF EXISTS `administrative_divisions`;
/*!40101 SET @saved_cs_client     = @@character_set_client */;
/*!40101 SET character_set_client = utf8 */;
CREATE TABLE `administrative_divisions` (
  `id` int(11) NOT NULL AUTO_INCREMENT COMMENT '主键ID',
  `parent_code` varchar(20) DEFAULT NULL COMMENT '上级编码',
  `parent_name` varchar(100) DEFAULT NULL COMMENT '上级名称',
  `code` varchar(20) NOT NULL COMMENT '行政区划编码，作为唯一标识',
  `name` varchar(100) NOT NULL COMMENT '行政区划名称',
  `sort_order` int(11) DEFAULT '0' COMMENT '排序',
  `status` varchar(20) DEFAULT 'active' COMMENT '状态 (如: active, inactive)',
  `grid_manager` varchar(100) DEFAULT NULL COMMENT '网格员',
  `remark` text COMMENT '备注',
  PRIMARY KEY (`id`),
  UNIQUE KEY `code` (`code`)
) ENGINE=InnoDB AUTO_INCREMENT=296 DEFAULT CHARSET=utf8mb4 COMMENT='行政区划表';
/*!40101 SET character_set_client = @saved_cs_client */;

--
-- Dumping data for table `administrative_divisions`
--

LOCK TABLES `administrative_divisions` WRITE;
/*!40000 ALTER TABLE `administrative_divisions` DISABLE KEYS */;
/*!40000 ALTER TABLE `administrative_divisions` ENABLE KEYS */;
UNLOCK TABLES;

--
-- Table structure for table `code_items`
--

DROP TABLE IF EXISTS `code_items`;
/*!40101 SET @saved_cs_client     = @@character_set_client */;
/*!40101 SET character_set_client = utf8 */;
CREATE TABLE `code_items` (
  `code_id` int(11) NOT NULL AUTO_INCREMENT COMMENT '代码项ID',
  `category` varchar(100) NOT NULL COMMENT '代码项类别 (如：工具名称、与户主关系)',
  `parent_name` varchar(100) DEFAULT NULL COMMENT '上级代码项名称 (如：通用工具)',
  `parent_value` varchar(100) DEFAULT NULL COMMENT '上级代码项值 (如：general)',
  `child_name` varchar(100) NOT NULL COMMENT '下级代码项名称 (如：Excel切割)',
  `child_value` varchar(100) NOT NULL COMMENT '下级代码项值 (如：split)',
  `sort_order` int(11) DEFAULT '0' COMMENT '排序',
  `is_storage` tinyint(1) DEFAULT '0' COMMENT '是否入库 (0为否、1为是)',
  `remark` text COMMENT '备注',
  `created_at` timestamp NULL DEFAULT CURRENT_TIMESTAMP COMMENT '创建时间',
  `updated_at` timestamp NULL DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP COMMENT '更新时间',
  PRIMARY KEY (`code_id`),
  UNIQUE KEY `uk_code_item` (`category`,`parent_value`,`child_value`)
) ENGINE=InnoDB AUTO_INCREMENT=43 DEFAULT CHARSET=utf8mb4 COMMENT='代码项配置表';
/*!40101 SET character_set_client = @saved_cs_client */;

--
-- Dumping data for table `code_items`
--

LOCK TABLES `code_items` WRITE;
/*!40000 ALTER TABLE `code_items` DISABLE KEYS */;
INSERT INTO `code_items` VALUES (30,'通用工具',NULL,NULL,'Excel切割','split',10,1,'将大型Excel文件切割成多个小文件，便于分批处理和传输。','2025-06-20 06:16:05','2025-06-20 06:16:05'),(31,'通用工具',NULL,NULL,'身份证号校验','id_validation',20,1,'对Excel中指定的身份证号码列进行格式和有效性校验，标记错误数据。','2025-06-20 06:16:05','2025-06-20 06:16:05'),(32,'通用工具',NULL,NULL,'文件读取概览','file_overview',30,1,'生成上传Excel文件（包括压缩包内文件）的详细概览信息，如文件大小、数据量等。','2025-06-20 06:16:05','2025-06-20 06:16:05'),(33,'居民台账',NULL,NULL,'居民信息治理','resident_governance',40,1,'居民信息治理工具，支持身份证校验、字段映射、行政区划校验等。','2025-06-20 06:16:05','2025-06-20 06:16:05'),(34,'家庭台账',NULL,NULL,'家庭信息治理','family_governance',50,1,'家庭信息治理工具，支持户主关系处理、身份证校验、数据整合、户号填充等。','2025-06-20 06:16:05','2025-06-20 06:16:05'),(35,'楼栋台账',NULL,NULL,'楼栋信息治理','building_governance',60,1,'楼栋信息治理工具，支持行政区划校验、必填字段验证、重复楼栋校验、数据标准化等。','2025-06-20 06:16:05','2025-06-20 06:16:05'),(36,'高频台账',NULL,NULL,'低保家庭合并','low_income_family_merge',70,1,'用于合并和治理低保家庭成员信息的工具。','2025-06-20 06:16:05','2025-06-20 06:16:05'),(37,'高频台账',NULL,NULL,'困境儿童','distressed_children',80,1,'用于管理和治理各类困境儿童信息的工具。','2025-06-20 06:16:05','2025-06-20 06:16:05'),(38,'高频台账','困境儿童','distressed_children','孤儿','orphan',81,1,'无父母或事实无人抚养的儿童类别。','2025-06-20 06:16:05','2025-06-20 06:16:05'),(39,'高频台账','困境儿童','distressed_children','事实无人抚养儿童','de_facto_unsupervised',82,1,'父母双方或一方失联、失能等情况导致事实无人抚养的儿童类别。','2025-06-20 06:16:05','2025-06-20 06:16:05'),(40,'高频台账','困境儿童','distressed_children','残疾儿童','disabled_children',83,1,'持有残疾证的儿童类别。','2025-06-20 06:16:05','2025-06-20 06:16:05'),(41,'高频台账','困境儿童','distressed_children','重病儿童','seriously_ill_children',84,1,'患有重大疾病的儿童类别。','2025-06-20 06:16:05','2025-06-20 06:16:05'),(42,'高频台账','困境儿童','distressed_children','其他困境儿童','other_distressed_children',85,1,'其他符合条件的困境儿童类别。','2025-06-20 06:16:05','2025-06-20 06:16:05');
/*!40000 ALTER TABLE `code_items` ENABLE KEYS */;
UNLOCK TABLES;

--
-- Table structure for table `process_records`
--

DROP TABLE IF EXISTS `process_records`;
/*!40101 SET @saved_cs_client     = @@character_set_client */;
/*!40101 SET character_set_client = utf8 */;
CREATE TABLE `process_records` (
  `id` int(11) NOT NULL AUTO_INCREMENT,
  `process_time` datetime NOT NULL,
  `processor` varchar(50) NOT NULL,
  `project` varchar(100) NOT NULL,
  `filename` varchar(255) NOT NULL,
  `total_records` int(11) DEFAULT '0',
  `processed_count` int(11) DEFAULT '0',
  `tool_name` varchar(50) NOT NULL,
  PRIMARY KEY (`id`)
) ENGINE=InnoDB AUTO_INCREMENT=3 DEFAULT CHARSET=utf8mb4;
/*!40101 SET character_set_client = @saved_cs_client */;

--
-- Dumping data for table `process_records`
--

LOCK TABLES `process_records` WRITE;
/*!40000 ALTER TABLE `process_records` DISABLE KEYS */;
INSERT INTO `process_records` VALUES (1,'2025-06-19 17:53:33','admin','省一表同享项目','桂殿社区中骏尚城居民底册.xlsx',3131,266,'family'),(2,'2025-06-19 19:08:19','admin','庐山市一表同享','桂殿社区中骏尚城居民底册.xlsx',3131,266,'family');
/*!40000 ALTER TABLE `process_records` ENABLE KEYS */;
UNLOCK TABLES;

--
-- Table structure for table `system_params`
--

DROP TABLE IF EXISTS `system_params`;
/*!40101 SET @saved_cs_client     = @@character_set_client */;
/*!40101 SET character_set_client = utf8 */;
CREATE TABLE `system_params` (
  `param_id` int(11) NOT NULL AUTO_INCREMENT COMMENT '参数ID',
  `param_key` varchar(255) NOT NULL COMMENT '参数键',
  `param_value` text COMMENT '参数值',
  `param_type` varchar(50) DEFAULT 'string' COMMENT '参数类型 (string, int, float, bool, json)',
  `description` text COMMENT '参数描述',
  `is_editable_by_admin` tinyint(1) DEFAULT '1' COMMENT '是否可由管理员编辑',
  `created_at` timestamp NULL DEFAULT CURRENT_TIMESTAMP COMMENT '创建时间',
  `updated_at` timestamp NULL DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP COMMENT '更新时间',
  PRIMARY KEY (`param_id`),
  UNIQUE KEY `param_key` (`param_key`)
) ENGINE=InnoDB AUTO_INCREMENT=21 DEFAULT CHARSET=utf8mb4 COMMENT='系统参数配置表';
/*!40101 SET character_set_client = @saved_cs_client */;

--
-- Dumping data for table `system_params`
--

LOCK TABLES `system_params` WRITE;
/*!40000 ALTER TABLE `system_params` DISABLE KEYS */;
INSERT INTO `system_params` VALUES (1,'LOGGING_LEVEL','INFO','string','日志级别 (INFO, DEBUG, WARNING, ERROR)',1,'2025-06-20 05:12:58','2025-06-20 05:12:58'),(2,'LOGGING_FORMAT','%(asctime)s - %(levelname)s - %(message)s','string','日志格式',0,'2025-06-20 05:12:58','2025-06-20 05:12:58'),(3,'FLASK_SECRET_KEY','your_secure_secret_key_here','string','Flask会话密钥 (生产环境请务必替换)',1,'2025-06-20 05:12:58','2025-06-20 05:12:58'),(4,'UPLOAD_FOLDER','/opt/excel_tools/uploads','string','文件上传目录',0,'2025-06-20 05:12:58','2025-06-20 05:12:58'),(5,'ALLOWED_EXTENSIONS','xlsx,xls,zip','string','允许的文件扩展名 (逗号分隔)',1,'2025-06-20 05:12:58','2025-06-20 05:12:58'),(6,'DATABASE_URI','mysql://root:Infra5%40Gep0int@10.94.187.220:3306/excel_tools','string','数据库连接URI',0,'2025-06-20 05:12:58','2025-06-20 05:12:58'),(7,'AUTO_DELETE_MINUTES','30','int','自动删除上传文件的时间 (分钟)',1,'2025-06-20 05:12:58','2025-06-20 05:12:58'),(8,'TEMPLATES_AUTO_RELOAD','True','bool','是否自动重载模板 (开发时开启)',1,'2025-06-20 05:12:58','2025-06-20 05:12:58'),(9,'SIMILARITY_THRESHOLD','0.3','float','字段相似度匹配阈值',1,'2025-06-20 05:12:58','2025-06-20 05:12:58'),(10,'MAX_ROWS_PER_SHEET','15000','int','单个Excel Sheet最大行数 (切割用)',1,'2025-06-20 05:12:58','2025-06-20 05:12:58');
/*!40000 ALTER TABLE `system_params` ENABLE KEYS */;
UNLOCK TABLES;

--
-- Table structure for table `templates`
--

DROP TABLE IF EXISTS `templates`;
/*!40101 SET @saved_cs_client     = @@character_set_client */;
/*!40101 SET character_set_client = utf8 */;
CREATE TABLE `templates` (
  `template_id` int(11) NOT NULL AUTO_INCREMENT COMMENT '模板ID',
  `template_name` varchar(255) NOT NULL COMMENT '模板名称，例如：居民模板，高龄津贴模板',
  `template_type` varchar(50) NOT NULL COMMENT '模板类型，例如：resident, family, building, high_freq',
  `subtype` varchar(100) DEFAULT NULL COMMENT '高频台账的二级细分类型，例如：高龄津贴, 困境儿童津贴',
  `description` text COMMENT '模板描述',
  `fields_json` json NOT NULL COMMENT '模板字段，JSON格式，包含字段名、类型、说明等',
  `required_fields_json` json NOT NULL COMMENT '必填字段，JSON格式，只包含必填字段名',
  `is_active` tinyint(1) DEFAULT '1' COMMENT '模板是否启用',
  `created_at` timestamp NULL DEFAULT CURRENT_TIMESTAMP COMMENT '创建时间',
  `updated_at` timestamp NULL DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP COMMENT '更新时间',
  `template_file_path` varchar(255) DEFAULT NULL COMMENT '模板文件存储路径',
  PRIMARY KEY (`template_id`)
) ENGINE=InnoDB AUTO_INCREMENT=4 DEFAULT CHARSET=utf8mb4 COMMENT='数据治理模板配置表';
/*!40101 SET character_set_client = @saved_cs_client */;

--
-- Dumping data for table `templates`
--

LOCK TABLES `templates` WRITE;
/*!40000 ALTER TABLE `templates` DISABLE KEYS */;
INSERT INTO `templates` VALUES (1,'居民台账','resident',NULL,'居民信息治理的通用模板','[{\"name\": \"区/县\", \"type\": \"string\"}, {\"name\": \"街道/乡镇\", \"type\": \"string\"}, {\"name\": \"社区/村\", \"type\": \"string\"}, {\"name\": \"身份证号\", \"type\": \"string\"}, {\"name\": \"居民姓名\", \"type\": \"string\"}, {\"name\": \"年龄\", \"type\": \"integer\"}, {\"name\": \"性别\", \"type\": \"string\"}, {\"name\": \"出生日期\", \"type\": \"date\"}, {\"name\": \"户口性质\", \"type\": \"string\"}, {\"name\": \"联系电话\", \"type\": \"string\"}, {\"name\": \"户籍地址\", \"type\": \"string\"}, {\"name\": \"户籍详细地址\", \"type\": \"string\"}, {\"name\": \"现居住地址\", \"type\": \"string\"}, {\"name\": \"居住详细地址\", \"type\": \"string\"}, {\"name\": \"居住类型\", \"type\": \"string\"}, {\"name\": \"民族\", \"type\": \"string\"}, {\"name\": \"政治面貌\", \"type\": \"string\"}, {\"name\": \"学历\", \"type\": \"string\"}, {\"name\": \"一卡通号码\", \"type\": \"string\"}, {\"name\": \"社保卡状态\", \"type\": \"string\"}, {\"name\": \"婚姻状况\", \"type\": \"string\"}, {\"name\": \"宗教信仰\", \"type\": \"string\"}, {\"name\": \"参保情况\", \"type\": \"string\"}, {\"name\": \"劳动力情况\", \"type\": \"string\"}, {\"name\": \"现就业状况\", \"type\": \"string\"}, {\"name\": \"健康状况\", \"type\": \"string\"}, {\"name\": \"当前居住情况\", \"type\": \"string\"}, {\"name\": \"生存状况\", \"type\": \"string\"}, {\"name\": \"死亡日期\", \"type\": \"date\"}, {\"name\": \"火化日期\", \"type\": \"date\"}, {\"name\": \"生存数据来源\", \"type\": \"string\"}, {\"name\": \"备注\", \"type\": \"string\"}]','[\"居民姓名\", \"身份证号\", \"区/县\", \"街道/乡镇\", \"社区/村\"]',1,'2025-06-19 08:28:04','2025-06-20 08:17:12',NULL),(2,'家庭台账','family',NULL,'家庭信息治理的通用模板','[{\"name\": \"区/县\", \"type\": \"string\"}, {\"name\": \"街道/乡镇\", \"type\": \"string\"}, {\"name\": \"社区/村\", \"type\": \"string\"}, {\"name\": \"户主身份证号\", \"type\": \"string\"}, {\"name\": \"户号\", \"type\": \"string\"}, {\"name\": \"户口本性质\", \"type\": \"string\"}, {\"name\": \"姓名\", \"type\": \"string\"}, {\"name\": \"身份证号码\", \"type\": \"string\"}, {\"name\": \"与户主关系\", \"type\": \"string\"}]','[\"户主身份证号\", \"身份证号码\", \"与户主关系\"]',1,'2025-06-19 08:28:04','2025-06-20 08:17:12',NULL),(3,'楼栋台账','building',NULL,'楼栋信息治理的通用模板','[{\"name\": \"楼栋详细地址\", \"type\": \"string\"}, {\"name\": \"楼栋编号\", \"type\": \"string\"}, {\"name\": \"区/县\", \"type\": \"string\"}, {\"name\": \"街道/乡镇\", \"type\": \"string\"}, {\"name\": \"社区/村\", \"type\": \"string\"}, {\"name\": \"楼栋类型\", \"type\": \"string\"}, {\"name\": \"楼栋层数\", \"type\": \"integer\"}, {\"name\": \"楼栋单元数\", \"type\": \"integer\"}, {\"name\": \"楼栋房屋数\", \"type\": \"integer\"}, {\"name\": \"土地性质\", \"type\": \"string\"}, {\"name\": \"房屋用途\", \"type\": \"string\"}, {\"name\": \"楼栋建筑面积\", \"type\": \"decimal\"}, {\"name\": \"楼栋图片\", \"type\": \"string\"}, {\"name\": \"楼栋名称\", \"type\": \"string\"}, {\"name\": \"楼栋房主姓名\", \"type\": \"string\"}, {\"name\": \"楼栋房主联系电话\", \"type\": \"string\"}, {\"name\": \"备注\", \"type\": \"string\"}]','[\"楼栋编号\", \"区/县\", \"街道/乡镇\", \"社区/村\", \"楼栋详细地址\"]',1,'2025-06-19 08:28:04','2025-06-20 08:17:12',NULL);
/*!40000 ALTER TABLE `templates` ENABLE KEYS */;
UNLOCK TABLES;

--
-- Table structure for table `users`
--

DROP TABLE IF EXISTS `users`;
/*!40101 SET @saved_cs_client     = @@character_set_client */;
/*!40101 SET character_set_client = utf8 */;
CREATE TABLE `users` (
  `user_id` int(11) NOT NULL AUTO_INCREMENT COMMENT '用户ID',
  `username` varchar(50) NOT NULL COMMENT '用户名',
  `password_hash` varchar(255) NOT NULL COMMENT '密码哈希值',
  `role` varchar(50) NOT NULL DEFAULT '普通用户' COMMENT '用户角色，例如：管理员、普通用户',
  `project` varchar(100) DEFAULT NULL COMMENT '用户所属项目',
  `is_active` tinyint(1) DEFAULT '1' COMMENT '用户是否启用',
  `created_at` timestamp NULL DEFAULT CURRENT_TIMESTAMP COMMENT '创建时间',
  `updated_at` timestamp NULL DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP COMMENT '更新时间',
  PRIMARY KEY (`user_id`),
  UNIQUE KEY `username` (`username`)
) ENGINE=InnoDB AUTO_INCREMENT=6 DEFAULT CHARSET=utf8mb4 COMMENT='系统用户表';
/*!40101 SET character_set_client = @saved_cs_client */;

--
-- Dumping data for table `users`
--

LOCK TABLES `users` WRITE;
/*!40000 ALTER TABLE `users` DISABLE KEYS */;
INSERT INTO `users` VALUES (1,'admin','adminpassword','管理员','省一表同享项目',1,'2025-06-19 08:37:17','2025-06-19 08:37:17'),(2,'shuwei','Epoint@shuwei','普通用户','庐山市一表同享项目',1,'2025-06-19 08:37:17','2025-06-19 08:37:17'),(3,'黎锦程','Epoint@ljc','普通用户','修水县一表同享项目',1,'2025-06-19 08:37:17','2025-06-19 08:37:17'),(4,'陈杭','Epoint@ch','普通用户','庐山市一表同享项目',1,'2025-06-19 08:37:17','2025-06-19 08:37:17'),(5,'陈宸','Epoint@cc','普通用户','庐山市一表同享项目',1,'2025-06-19 08:37:17','2025-06-19 08:37:17');
/*!40000 ALTER TABLE `users` ENABLE KEYS */;
UNLOCK TABLES;

--
-- Dumping routines for database 'excel_tools'
--
/*!40103 SET TIME_ZONE=@OLD_TIME_ZONE */;

/*!40101 SET SQL_MODE=@OLD_SQL_MODE */;
/*!40014 SET FOREIGN_KEY_CHECKS=@OLD_FOREIGN_KEY_CHECKS */;
/*!40014 SET UNIQUE_CHECKS=@OLD_UNIQUE_CHECKS */;
/*!40101 SET CHARACTER_SET_CLIENT=@OLD_CHARACTER_SET_CLIENT */;
/*!40101 SET CHARACTER_SET_RESULTS=@OLD_CHARACTER_SET_RESULTS */;
/*!40101 SET COLLATION_CONNECTION=@OLD_COLLATION_CONNECTION */;
/*!40111 SET SQL_NOTES=@OLD_SQL_NOTES */;

-- Dump completed on 2025-06-20 17:43:04
