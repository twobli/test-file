const graphSchemaDefinitions = {
  'STD-MED-10': {
    root: 'Disease',
    mapping: '书籍与文献样例使用 nodes[] 和 relationships[]。从 labels 及节点说明识别实体类型，从边类型和端点含义归并关系，保留原始 id、gid 和证据位置。',
    entities: {
      Disease: { label: '疾病', fields: { code: '疾病编码', codeSystem: '编码体系' } },
      Etiology: { label: '病因或危险因素' },
      Symptom: { label: '症状与体征' },
      CarePathway: { label: '就医与检查路径' },
      Treatment: { label: '治疗方式' },
      Prognosis: { label: '预后与结局' },
      DailyCare: { label: '日常管理' }
    },
    relations: [
      ['病因', 'HAS_ETIOLOGY', 'Disease', 'Etiology', '病因、致病机制、高危因素。映射时结合证据区分致病因素和风险因素。'],
      ['症状', 'HAS_SYMPTOM', 'Disease', 'Symptom', '临床表现、相关（症状）。'],
      ['就医', 'HAS_CARE_PATHWAY', 'Disease', 'CarePathway', '就诊科室、筛查及检查路径。'],
      ['治疗', 'HAS_TREATMENT', 'Disease', 'Treatment', '治疗、药物治疗、手术治疗及辅助治疗。'],
      ['预后', 'HAS_PROGNOSIS', 'Disease', 'Prognosis', '预后、预后状况及有依据的结局描述。'],
      ['日常', 'HAS_DAILY_CARE', 'Disease', 'DailyCare', '按来源中的日常管理内容映射，缺少直接证据时不建立关系。']
    ]
  },
  'STD-MED-11': {
    root: 'Drug',
    mapping: '药品说明书样例在 drugs[] 下保存各药品的 entities[] 和 relationships[]。以图谱标识和实体标识共同定位源实体，按实体类型、关系类型和条目语义映射。',
    entities: {
      Drug: { label: '药品', fields: { genericName: '通用名', dosageForm: '剂型', strength: '规格' } },
      Manufacturer: { label: '生产企业' },
      Pharmacology: { label: '药物作用' },
      Ingredient: { label: '药物成分' },
      Dosage: { label: '用法用量', fields: { route: '给药途径', amount: '剂量原文', frequency: '给药频次' } },
      Population: { label: '适用人群', fields: { condition: '适用条件' } },
      Contraindication: { label: '禁忌人群或情形' },
      Toxicology: { label: '药物毒理' },
      AdverseReaction: { label: '不良反应', fields: { organSystem: '系统器官分类' } }
    },
    relations: [
      ['生产厂家', 'PRODUCED_BY', 'Drug', 'Manufacturer', '生产于。'],
      ['药物作用', 'HAS_PHARMACOLOGY', 'Drug', 'Pharmacology', '具有药理毒理，从原文识别药理作用段落。'],
      ['药物成分', 'HAS_INGREDIENT', 'Drug', 'Ingredient', '具有成份。'],
      ['用法用量', 'HAS_DOSAGE', 'Drug', 'Dosage', '具有用法用量。剂量与单位按说明书原文记录。'],
      ['适用人群', 'HAS_APPLICABLE_POPULATION', 'Drug', 'Population', '特殊人群用药及适应证中明确陈述的人群与条件。'],
      ['禁忌人群', 'HAS_CONTRAINDICATION', 'Drug', 'Contraindication', '具有禁忌。'],
      ['药物毒理', 'HAS_TOXICOLOGY', 'Drug', 'Toxicology', '具有药理毒理，从原文识别毒理段落。'],
      ['不良反应', 'HAS_ADVERSE_REACTION', 'Drug', 'AdverseReaction', '具有不良反应，可附系统器官分类。']
    ]
  },
  'STD-MED-12': {
    root: 'Examination',
    mapping: '样例中的「检验检查」「通用」「手术操作」是宽泛标签。按端点及关系说明识别方法、步骤、指标、原理和仪器，专属关系缺失时以明确的来源内容为准。',
    entities: {
      Examination: { label: '检验检查项目' },
      Method: { label: '检查方法' },
      Procedure: { label: '检查步骤', fields: { sequence: { type: 'integer', minimum: 1, description: '步骤序号' } } },
      Indicator: { label: '结果指标', fields: { unit: '计量单位', referenceRange: '参考范围原文', applicableContext: '参考范围适用条件' } },
      Principle: { label: '检查原理' },
      Instrument: { label: '检查仪器', fields: { model: '仪器型号' } }
    },
    relations: [
      ['检查方法', 'USES_METHOD', 'Examination', 'Method', '检验、辅助检查、实验室检查或影像学检查。'],
      ['检查流程', 'HAS_STEP', 'Examination', 'Procedure', '包含、阶段。顺序明确时记录步骤序号。'],
      ['结果指标', 'REPORTS_INDICATOR', 'Examination', 'Indicator', '具有数值、异常指标、诊断标准或正常参考值。'],
      ['检查原理', 'HAS_PRINCIPLE', 'Examination', 'Principle', '依据关系说明提取原理，例如有明确原文的病理生理或研究结论。'],
      ['检查仪器', 'USES_INSTRUMENT', 'Examination', 'Instrument', '从包含、具有参数等关系及来源说明中确定设备实体。']
    ]
  },
  'STD-MED-13': {
    root: 'Surgery',
    mapping: '样例以「手术操作」「检验检查」「通用」组织节点。结合原文与关系方向识别各手术环节，术前检查可引用检验检查项目标识。',
    entities: {
      Surgery: { label: '手术操作' },
      Equipment: { label: '器材或耗材' },
      Anesthesia: { label: '麻醉方式' },
      AdministrationRoute: { label: '给药途径' },
      Precaution: { label: '注意事项', fields: { phase: '适用阶段' } },
      Examination: { label: '术前检查项目' },
      OperativeStep: { label: '术中操作步骤', fields: { sequence: { type: 'integer', minimum: 1, description: '操作顺序' } } },
      Nursing: { label: '护理操作', fields: { phase: '护理阶段' } }
    },
    relations: [
      ['使用器材', 'USES_EQUIPMENT', 'Surgery', 'Equipment', '从包含关系及器材、耗材说明中提取。'],
      ['麻醉方式', 'USES_ANESTHESIA', 'Surgery', 'Anesthesia', '依据来源对麻醉的描述细化包含关系。'],
      ['给药途径', 'HAS_ADMINISTRATION_ROUTE', 'Surgery', 'AdministrationRoute', '用药途径，按手术及药物来源的明确描述映射。'],
      ['注意事项', 'HAS_PRECAUTION', 'Surgery', 'Precaution', '禁忌症、并发症、不良反应或围手术期注意事项。'],
      ['术前检查', 'REQUIRES_PREOP_EXAM', 'Surgery', 'Examination', '辅助检查，按原文确认检查发生于术前。'],
      ['术中操作', 'HAS_OPERATIVE_STEP', 'Surgery', 'OperativeStep', '由包含关系和手术过程说明归并，顺序明确时记录序号。'],
      ['护理操作', 'HAS_NURSING_CARE', 'Surgery', 'Nursing', '由包含、术后康复等关系识别护理操作与适用阶段。']
    ]
  },
  'STD-MED-14': {
    root: 'Patient',
    mapping: '沿用 Patient → Visit → 就诊字段三级结构。第N次就诊归一为 HAS_VISIT，并记录原有就诊顺序。就诊字段以 name/value 保存，类别按字段语义归入需规要素。',
    entities: {
      Patient: {
        label: '患者',
        fields: {
          patientKey: { type: 'string', minLength: 1, description: '脱敏患者标识' },
          sex: '性别', visitCount: { type: 'integer', minimum: 0, description: '就诊次数' }
        },
        required: ['patientKey']
      },
      Visit: {
        label: '就诊',
        fields: {
          caseId: { type: 'string', minLength: 1, description: '脱敏就诊记录标识' },
          visitDate: '就诊日期', onsetDate: '初发日期', preliminaryDiagnosis: '初步诊断',
          age: { type: 'number', minimum: 0, description: '就诊年龄' },
          isFollowUp: { type: 'boolean', description: '是否复诊' }
        },
        required: ['caseId']
      },
      VisitField: {
        label: '就诊字段',
        fields: {
          category: { type: 'string', enum: ['全身病史', '眼病史', '检验检查结果', '主诉症状', '手术方式', '用药用量', '医学影像'], description: '病历要素类别' },
          value: { type: ['string', 'number', 'boolean'], description: '字段原值' },
          laterality: { type: 'string', enum: ['左眼', '右眼', '双眼', '未记录', '不适用'], description: '眼别' },
          unit: '计量单位', imageRef: '有权限控制的脱敏影像引用'
        },
        required: ['category', 'value']
      }
    },
    relations: [
      ['人口统计信息', 'HAS_VISIT', 'Patient', 'Visit', '患者编号、性别记录在患者节点。年龄、日期记录在就诊节点。源关系第N次就诊映射为本边。', true],
      ['全身病史、眼病史、检验检查结果、主诉症状、手术方式、用药用量、医学影像', 'HAS_FIELD', 'Visit', 'VisitField', '包含字段。左右眼分别记录。影像所见按文字存储，存在合规影像资源时可附引用。']
    ],
    check: '同一患者的就诊顺序应唯一，每条就诊归属一个患者，每个就诊字段归属一条就诊。病历示例只使用合成标识。'
  }
};

function buildGraphJsonSchema(definition, code, title, sourceTypes) {
  const nonEmptyText = { type: 'string', minLength: 1 };
  const object = (properties, required) => ({ type: 'object', properties, required, additionalProperties: false });
  const reference = name => ({ $ref: `#/$defs/${name}` });
  const nodes = Object.fromEntries(Object.entries(definition.entities).map(([type, entity]) => {
    const properties = {
      id: { ...nonEmptyText, description: '图谱内唯一实体标识' },
      type: { const: type },
      name: { ...nonEmptyText, description: entity.label },
      description: { type: 'string', description: '实体说明' },
      sourceGraphId: { ...nonEmptyText, description: '源图谱标识或 gid' },
      sourceEntityId: { ...nonEmptyText, description: '源实体标识或 id' }
    };
    for (const [field, rule] of Object.entries(entity.fields || {})) {
      properties[field] = typeof rule === 'string' ? { ...nonEmptyText, description: rule } : rule;
    }
    return [type, object(properties, ['id', 'type', 'name', ...(entity.required || [])])];
  }));
  const edges = definition.relations.map(([, relation, from, to, , ordered]) => {
    const properties = {
      type: { const: relation },
      sourceId: nonEmptyText,
      sourceType: { const: from },
      targetId: nonEmptyText,
      targetType: { const: to },
      evidence: reference('Evidence')
    };
    if (ordered) properties.sequence = { type: 'integer', minimum: 1, description: '患者第几次就诊' };
    return object(properties, Object.keys(properties));
  });

  return {
    $schema: 'https://json-schema.org/draft/2020-12/schema',
    title: `${title} · Schema`,
    ...object({
      standardCode: { const: code },
      graphId: nonEmptyText,
      nodes: { type: 'array', items: { oneOf: Object.keys(nodes).map(reference) }, contains: reference(definition.root) },
      relationships: { type: 'array', items: { oneOf: edges } }
    }, ['standardCode', 'graphId', 'nodes', 'relationships']),
    $defs: {
      Evidence: object({
        type: { enum: sourceTypes },
        reference: { ...nonEmptyText, description: '资料标识或名称' },
        locator: { ...nonEmptyText, description: '页码、章节、说明书条目或脱敏记录位置' }
      }, ['type', 'reference', 'locator']),
      ...nodes
    }
  };
}

function buildGraphSchemaExample(definition, code) {
  const makeEdge = index => {
    const [, type, sourceType, targetType, , ordered] = definition.relations[index];
    return {
      type,
      sourceId: `example:${sourceType}`,
      sourceType,
      targetId: `example:${targetType}`,
      targetType,
      ...(ordered ? { sequence: 1 } : {}),
      evidence: {
        type: code === 'STD-MED-14' ? '临床数据' : code === 'STD-MED-11' ? '药品说明书' : '医学文献',
        reference: '示例资料',
        locator: '示例条目'
      }
    };
  };
  const relationships = [makeEdge(0)];
  if (code === 'STD-MED-14') relationships.push(makeEdge(1));
  const types = new Set(relationships.flatMap(edge => [edge.sourceType, edge.targetType]));
  const caseFields = {
    Patient: { patientKey: 'DEMO-PATIENT' },
    Visit: { caseId: 'DEMO-VISIT' },
    VisitField: { category: '主诉症状', value: '示例字段值' }
  };
  return {
    standardCode: code,
    graphId: 'example:graph',
    nodes: Array.from(types, type => ({
      id: `example:${type}`, type, name: `${definition.entities[type].label}（示例）`, ...caseFields[type]
    })),
    relationships
  };
}
