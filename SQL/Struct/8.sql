-- ----------------------------
-- Procedure structure for getCharsByAccountMin
-- ----------------------------
DROP PROCEDURE IF EXISTS `getCharsByAccountMin`;
DELIMITER ;;
CREATE DEFINER=`root`@`localhost` PROCEDURE `getCharsByAccountMin`(idaccount int)
BEGIN

    SELECT UI.ID_USER,
           UI.NAME,
           UI.LAST_POS,
           UI.BODY, 
           UI.HEAD,
           UI.WEAPON_ANIM,
           UI.SHIELD_ANIM, 
           UI.HELMET_ANIM,
           US.NIVEL,
           UF.Muerto,
           UF.Navegando 
    FROM USER_INFO AS UI
    INNER JOIN USER_STATS AS US ON 
        UI.ID_USER = US.ID_USER
        INNER JOIN USER_FLAGS AS UF ON
            UI.ID_USER = UF.ID_USER 
	WHERE ID_ACCOUNT = idaccount;

END
;;
DELIMITER ;