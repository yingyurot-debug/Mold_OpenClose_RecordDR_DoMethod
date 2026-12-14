/* ================================================================
   MDACT 模具开合模记录表 - 历史开合模次数导入
   表       : Mold_OpenClose_Record
   唯一判断 : EAM_EqAssetId + ProductSOName
              （跟随表上唯一约束 UQ_MoldOpenClose_SOName，
                一个模具 + 一个生产单号只能有一条记录）
   处理方式 : 已存在 → UPDATE 覆盖；不存在 → INSERT 新增
              Excel 内同键多行 → 只保留创建时间最新的一行
   开合模次数 : ProductQty / ActualCavityNum（系统算，不从 Excel 取）
   作者     : BS22065   2026-12-13
   ================================================================ */

ALTER PROCEDURE [dbo].[Mold_OpenClose_RecordDR_DoMethod]
    @I_Sender             NVARCHAR(200)  = '',
    @I_ReturnMessage      NVARCHAR(MAX)  = '' OUTPUT,
    @I_ExceptionFieldName NVARCHAR(100)  = '' OUTPUT,
    @I_LanguageId         CHAR(1)        = '1',
    @I_PlugInCommand      VARCHAR(5)     = '',
    @I_OrBitUserId        CHAR(12)       = '',
    @I_OrBitUserName      NVARCHAR(100)  = '',
    @I_ResourceId         CHAR(12)       = '',
    @I_ResourceName       NVARCHAR(100)  = '',
    @I_PKid               CHAR(12)       = '',
    @I_ParentPKId         CHAR(12)       = '',
    @I_Parameter          NVARCHAR(MAX)  = '',
    @FileName             NVARCHAR(50)   = '',
    @SheetName            NVARCHAR(50)   = '',
    @DataFormat           CHAR(10)       = '',
    @SubmitData           NVARCHAR(MAX)  = '',
    @FtpFileId            CHAR(12)       = ''
AS
BEGIN
    SET NOCOUNT ON;
    SET @I_ReturnMessage = '';
    SET @I_ExceptionFieldName = '';

    /* 点按钮阶段：平台先不带数据调一次用于弹框，必须返回 0 */
    IF LTRIM(RTRIM(ISNULL(@SubmitData, ''))) = ''
        RETURN 0;

    DECLARE @Xml XML;
    SET @Xml = TRY_CAST(@SubmitData AS XML);

    IF @Xml IS NULL
    BEGIN
        SET @I_ReturnMessage = N'ServerMessage:导入报文不是合法的 XML';
        RETURN -1;
    END

    /* ============ 1. 解析报文（元素写法 / 属性写法 通用） ============ */
    DECLARE @T TABLE
    (
        MolDDevelopment NVARCHAR(50),
        ProductSOName   NVARCHAR(50),
        ProductQty      NVARCHAR(50),
        ActualCavityNum NVARCHAR(50),
        RemarkOne       NVARCHAR(500),
        CreateTime      NVARCHAR(50)
    );

    IF @Xml.exist('//*[ProductSOName or @ProductSOName]') = 0
    BEGIN
        SET @I_ReturnMessage = N'ServerMessage:报文里找不到 ProductSOName 列，无法识别模板';
        RETURN -1;
    END

    INSERT INTO @T (MolDDevelopment, ProductSOName, ProductQty, ActualCavityNum, RemarkOne, CreateTime)
    SELECT COALESCE(T.c.value('(MolDDevelopment/text())[1]', 'NVARCHAR(50)'),
                    T.c.value('@MolDDevelopment', 'NVARCHAR(50)'), ''),
           COALESCE(T.c.value('(ProductSOName/text())[1]', 'NVARCHAR(50)'),
                    T.c.value('@ProductSOName', 'NVARCHAR(50)'), ''),
           COALESCE(T.c.value('(ProductQty/text())[1]', 'NVARCHAR(50)'),
                    T.c.value('@ProductQty', 'NVARCHAR(50)'), ''),
           COALESCE(T.c.value('(ActualCavityNum/text())[1]', 'NVARCHAR(50)'),
                    T.c.value('@ActualCavityNum', 'NVARCHAR(50)'), ''),
           COALESCE(T.c.value('(RemarkOne/text())[1]', 'NVARCHAR(500)'),
                    T.c.value('@RemarkOne', 'NVARCHAR(500)'), ''),
           COALESCE(T.c.value('(CreateTime/text())[1]', 'NVARCHAR(50)'),
                    T.c.value('@CreateTime', 'NVARCHAR(50)'), '')
      FROM @Xml.nodes('//*[ProductSOName or @ProductSOName]') T(c);

    DECLARE @ExcelRows INT;
    SELECT @ExcelRows = COUNT(*) FROM @T;

    /* ============ 2. 清洗 + 用模号反查模具主键 ============ */
    /*  模板有模号列 → EAM_EqAsset.AssetNumber 反查 EAM_EqAssetId
        模板没有模号列 → 用当前父级 @I_ParentPKId                      */
    DECLARE @D TABLE
    (
        RowId              INT IDENTITY(1, 1),
        MolDDevelopment    NVARCHAR(50),
        EAM_EqAssetId      CHAR(20),
        ProductSOName      NVARCHAR(50),
        ProductQty         DECIMAL(18, 4),
        ActualCavityNum    INT,
        MoldOpenCloseTimes DECIMAL(18, 4),
        RemarkOne          NVARCHAR(500),
        CreateTime         DATETIME,
        CTimeRaw           NVARCHAR(50),
        CTimeOK            BIT
    );

    INSERT INTO @D (MolDDevelopment, EAM_EqAssetId, ProductSOName, ProductQty,
                    ActualCavityNum, RemarkOne, CreateTime, CTimeRaw, CTimeOK)
    SELECT LTRIM(RTRIM(t.MolDDevelopment)),
           COALESCE(LTRIM(RTRIM(a.EAM_EqAssetId)),
                    CASE WHEN LTRIM(RTRIM(t.MolDDevelopment)) = ''
                         THEN NULLIF(LTRIM(RTRIM(@I_ParentPKId)), '') END),
           LTRIM(RTRIM(t.ProductSOName)),
           ISNULL(TRY_CONVERT(DECIMAL(18, 4), REPLACE(ISNULL(t.ProductQty, ''), ',', '')), 0),
           ISNULL(TRY_CONVERT(INT, TRY_CONVERT(DECIMAL(18, 4), REPLACE(ISNULL(t.ActualCavityNum, ''), ',', ''))), 0),
           NULLIF(LTRIM(RTRIM(ISNULL(t.RemarkOne, ''))), ''),
           ISNULL(x.dt, GETDATE()),
           v.v,
           CASE WHEN x.dt IS NULL THEN 0 ELSE 1 END
      FROM @T t
      LEFT JOIN dbo.EAM_EqAsset a
             ON LTRIM(RTRIM(a.AssetNumber)) = LTRIM(RTRIM(t.MolDDevelopment))
     CROSS APPLY (SELECT NULLIF(LTRIM(RTRIM(ISNULL(t.CreateTime, ''))), '') AS v) v
     CROSS APPLY (SELECT COALESCE(
                          /* a. 2026/12/13 18:47、2026-12-13T18:47:00+08:00、带毫秒 */
                          TRY_CONVERT(DATETIME, REPLACE(LEFT(REPLACE(v.v, 'T', ' '), 19), '/', '-'), 120),
                          /* b. 交给 SQL Server 按默认格式再试一次 */
                          TRY_CONVERT(DATETIME, v.v),
                          /* c. Excel 日期序列号，如 46332.78 */
                          CASE WHEN TRY_CONVERT(FLOAT, v.v) > 20000
                                AND TRY_CONVERT(FLOAT, v.v) < 80000
                               THEN DATEADD(SECOND,
                                            (TRY_CONVERT(FLOAT, v.v) - 25569) * 86400,
                                            CONVERT(DATETIME, '19700101'))
                          END
                      ) AS dt) x
     WHERE LTRIM(RTRIM(ISNULL(t.ProductSOName, ''))) <> '';

    IF NOT EXISTS (SELECT 1 FROM @D)
    BEGIN
        SET @I_ReturnMessage = N'ServerMessage:没有可导入的有效行（生产单号为空）';
        RETURN -1;
    END

    /* 模号必须能定位到模具 */
    IF EXISTS (SELECT 1 FROM @D WHERE ISNULL(EAM_EqAssetId, '') = '')
    BEGIN
        DECLARE @Bad NVARCHAR(1000);
        SET @Bad = '';

        SELECT @Bad = @Bad + CASE WHEN @Bad = '' THEN '' ELSE N',' END
                    + ISNULL(NULLIF(MolDDevelopment, ''), ProductSOName)
          FROM (SELECT DISTINCT MolDDevelopment, ProductSOName
                  FROM @D WHERE ISNULL(EAM_EqAssetId, '') = '') x;

        SET @I_ReturnMessage = N'ServerMessage:以下模号定位不到模具，请检查模号或从模具详情页点导入：' + @Bad;
        SET @I_ExceptionFieldName = 'MolDDevelopment';
        RETURN -1;
    END

    /* 创建时间必须来自 Excel，解析不了就直接报错，绝不用当前时间顶替 */
    IF EXISTS (SELECT 1 FROM @D WHERE CTimeOK = 0)
    BEGIN
        DECLARE @BadTime NVARCHAR(1000);
        SET @BadTime = '';

        SELECT @BadTime = @BadTime + CASE WHEN @BadTime = '' THEN '' ELSE N' | ' END
                    + ISNULL(NULLIF(CTimeRaw, ''), N'<空>')
          FROM (SELECT DISTINCT CTimeRaw FROM @D WHERE CTimeOK = 0) x;

        SET @I_ReturnMessage = N'ServerMessage:创建时间无法识别，Excel 原值：' + @BadTime
                             + N'。请把该列统一为 2026/12/13 18:47 这种格式。';
        SET @I_ExceptionFieldName = 'CreateTime';
        RETURN -1;
    END

    /* ============ 3. Excel 内同键去重：模具+单号 只留创建时间最新的一行 ============ */
    DECLARE @AllRows  INT;
    DECLARE @KeepRows INT;
    DECLARE @DupRows  INT;
    SELECT @AllRows = COUNT(*) FROM @D;

    DELETE d
      FROM @D d
     INNER JOIN (SELECT RowId,
                        ROW_NUMBER() OVER (PARTITION BY EAM_EqAssetId, ProductSOName
                                           ORDER BY CreateTime DESC, RowId DESC) AS rn
                   FROM @D) x
             ON x.RowId = d.RowId
    WHERE x.rn > 1;

    SELECT @KeepRows = COUNT(*) FROM @D;
    SET @DupRows = @AllRows - @KeepRows;

    /* ============ 4. 开合模次数 = 本次生产数量 / 实际使用腔数 ============ */
    UPDATE @D
       SET MoldOpenCloseTimes = CASE WHEN ActualCavityNum > 0
                                     THEN CAST(ProductQty / CAST(ActualCavityNum AS DECIMAL(18, 4)) AS DECIMAL(18, 4))
                                     ELSE 0 END;

    DECLARE @Upd INT;
    DECLARE @Ins INT;
    SET @Upd = 0;
    SET @Ins = 0;

    BEGIN TRY
        BEGIN TRANSACTION;

        /* ============ 5. 已存在的（模具+单号）→ 覆盖更新 ============ */
        UPDATE r
           SET r.ProductQty         = d.ProductQty,
               r.ActualCavityNum    = d.ActualCavityNum,
               r.MoldOpenCloseTimes = d.MoldOpenCloseTimes,
               r.RemarkOne          = d.RemarkOne,
               r.CreateTime         = d.CreateTime,
               r.IsCancel           = 0
          FROM dbo.Mold_OpenClose_Record r
         INNER JOIN @D d
                 ON LTRIM(RTRIM(r.EAM_EqAssetId)) = d.EAM_EqAssetId
                AND LTRIM(RTRIM(r.ProductSOName)) = d.ProductSOName;

        SET @Upd = @@ROWCOUNT;

        /* ============ 6. 剩下没有的 → 新增，主键走平台取号 ============ */
        DECLARE @NewPK CHAR(12);
        DECLARE @Aid   CHAR(20);
        DECLARE @SON   NVARCHAR(50);
        DECLARE @Qty   DECIMAL(18, 4);
        DECLARE @Cav   INT;
        DECLARE @Times DECIMAL(18, 4);
        DECLARE @Rmk   NVARCHAR(500);
        DECLARE @CT    DATETIME;

        DECLARE cur CURSOR LOCAL FAST_FORWARD FOR
            SELECT d.EAM_EqAssetId, d.ProductSOName, d.ProductQty,
                   d.ActualCavityNum, d.MoldOpenCloseTimes, d.RemarkOne, d.CreateTime
              FROM @D d
             WHERE NOT EXISTS (SELECT 1 FROM dbo.Mold_OpenClose_Record r
                                WHERE LTRIM(RTRIM(r.EAM_EqAssetId)) = d.EAM_EqAssetId
                                  AND LTRIM(RTRIM(r.ProductSOName)) = d.ProductSOName);

        OPEN cur;
        FETCH NEXT FROM cur INTO @Aid, @SON, @Qty, @Cav, @Times, @Rmk, @CT;

        WHILE @@FETCH_STATUS = 0
        BEGIN
            SET @NewPK = '';
            EXEC dbo.SysGetObjectPKId '', 'Mold_OpenClose_Record', @NewPK OUTPUT;

            IF ISNULL(@NewPK, '') = ''
            BEGIN
                CLOSE cur;
                DEALLOCATE cur;
                SET @I_ReturnMessage = N'ServerMessage:主键申请失败，请检查 dbo.SysGetObjectPKId';
                ROLLBACK TRANSACTION;
                RETURN -1;
            END

            INSERT INTO dbo.Mold_OpenClose_Record
                (Mold_OpenClose_RecordId, EAM_EqAssetId, ProductSOName, ProductQty,
                 ActualCavityNum, MoldOpenCloseTimes, CreateTime, Creator, IsCancel, RemarkOne, RemarkTwo)
            VALUES
                (@NewPK, @Aid, @SON, @Qty, @Cav, @Times, @CT, @I_OrBitUserName, 0, @Rmk, NULL);

            SET @Ins = @Ins + 1;
            FETCH NEXT FROM cur INTO @Aid, @SON, @Qty, @Cav, @Times, @Rmk, @CT;
        END

        CLOSE cur;
        DEALLOCATE cur;

        COMMIT TRANSACTION;
    END TRY
    BEGIN CATCH
        IF CURSOR_STATUS('local', 'cur') >= 0
        BEGIN
            CLOSE cur;
            DEALLOCATE cur;
        END

        IF @@TRANCOUNT > 0
            ROLLBACK TRANSACTION;

        SET @I_ReturnMessage = N'ServerMessage:导入失败已回滚 —— ' + ERROR_MESSAGE();
        RETURN -1;
    END CATCH

    SET @I_ReturnMessage = N'导入完成：Excel ' + CAST(@ExcelRows AS NVARCHAR(10)) + N' 行，'
                         + CASE WHEN @DupRows > 0
                                THEN N'同单号重复 ' + CAST(@DupRows AS NVARCHAR(10)) + N' 行（已保留最新），'
                                ELSE N'' END
                         + N'有效 ' + CAST(@KeepRows AS NVARCHAR(10)) + N' 行，'
                         + N'新增 ' + CAST(@Ins AS NVARCHAR(10)) + N' 行，'
                         + N'更新 ' + CAST(@Upd AS NVARCHAR(10)) + N' 行。';

    RETURN 0;
END
GO
