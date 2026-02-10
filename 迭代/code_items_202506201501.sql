INSERT INTO excel_tools.code_items (category,parent_name,parent_value,child_name,child_value,sort_order,is_storage,remark,created_at,updated_at) VALUES
	 ('通用工具',NULL,NULL,'Excel切割','split',10,1,'将大型Excel文件切割成多个小文件，便于分批处理和传输。','2025-06-20 14:16:05','2025-06-20 14:16:05'),
	 ('通用工具',NULL,NULL,'身份证号校验','id_validation',20,1,'对Excel中指定的身份证号码列进行格式和有效性校验，标记错误数据。','2025-06-20 14:16:05','2025-06-20 14:16:05'),
	 ('通用工具',NULL,NULL,'文件读取概览','file_overview',30,1,'生成上传Excel文件（包括压缩包内文件）的详细概览信息，如文件大小、数据量等。','2025-06-20 14:16:05','2025-06-20 14:16:05'),
	 ('居民台账',NULL,NULL,'居民信息治理','resident_governance',40,1,'居民信息治理工具，支持身份证校验、字段映射、行政区划校验等。','2025-06-20 14:16:05','2025-06-20 14:16:05'),
	 ('家庭台账',NULL,NULL,'家庭信息治理','family_governance',50,1,'家庭信息治理工具，支持户主关系处理、身份证校验、数据整合、户号填充等。','2025-06-20 14:16:05','2025-06-20 14:16:05'),
	 ('楼栋台账',NULL,NULL,'楼栋信息治理','building_governance',60,1,'楼栋信息治理工具，支持行政区划校验、必填字段验证、重复楼栋校验、数据标准化等。','2025-06-20 14:16:05','2025-06-20 14:16:05'),
	 ('高频台账',NULL,NULL,'低保家庭合并','low_income_family_merge',70,1,'用于合并和治理低保家庭成员信息的工具。','2025-06-20 14:16:05','2025-06-20 14:16:05'),
	 ('高频台账',NULL,NULL,'困境儿童','distressed_children',80,1,'用于管理和治理各类困境儿童信息的工具。','2025-06-20 14:16:05','2025-06-20 14:16:05'),
	 ('高频台账','困境儿童','distressed_children','孤儿','orphan',81,1,'无父母或事实无人抚养的儿童类别。','2025-06-20 14:16:05','2025-06-20 14:16:05'),
	 ('高频台账','困境儿童','distressed_children','事实无人抚养儿童','de_facto_unsupervised',82,1,'父母双方或一方失联、失能等情况导致事实无人抚养的儿童类别。','2025-06-20 14:16:05','2025-06-20 14:16:05');
INSERT INTO excel_tools.code_items (category,parent_name,parent_value,child_name,child_value,sort_order,is_storage,remark,created_at,updated_at) VALUES
	 ('高频台账','困境儿童','distressed_children','残疾儿童','disabled_children',83,1,'持有残疾证的儿童类别。','2025-06-20 14:16:05','2025-06-20 14:16:05'),
	 ('高频台账','困境儿童','distressed_children','重病儿童','seriously_ill_children',84,1,'患有重大疾病的儿童类别。','2025-06-20 14:16:05','2025-06-20 14:16:05'),
	 ('高频台账','困境儿童','distressed_children','其他困境儿童','other_distressed_children',85,1,'其他符合条件的困境儿童类别。','2025-06-20 14:16:05','2025-06-20 14:16:05');