USE `aoserver_dev`;
DROP procedure IF EXISTS `sp_deletechar`;

DELIMITER $$
USE `aoserver_dev`$$
CREATE PROCEDURE `sp_deletechar` (in userID int)
BEGIN
	-- IglorioN: Stored procedure to delete all character info in database
    
	DELETE FROM account_char_share
WHERE 
	ID_USER = userID;
    
 	DELETE FROM guild_member 
WHERE
    ID_USER = userID;
    
 	DELETE FROM guild_request 
WHERE
    ID_USER = userID;
    
	DELETE FROM guild_votation 
WHERE
    ID_USER = userID;
    
	DELETE FROM statictics 
WHERE
    ID_USER = userID;
    
	DELETE FROM user_attributes 
WHERE
    ID_USER = userID;
    
    
	DELETE FROM user_bank 
WHERE
    ID_USER = userID;
    
 	DELETE FROM user_ban_detail 
WHERE
    ID_USER = userID;
    
 	DELETE FROM user_faction 
WHERE
    ID_USER = userID;
    
	DELETE FROM USER_FLAGS 
WHERE
    ID_USER = userID;
    
	DELETE FROM user_guild_petitions_record 
WHERE
    ID_USER = userID;
    
	DELETE FROM user_guild_record 
WHERE
    ID_USER = userID;  
    
	DELETE FROM user_info 
WHERE
    ID_USER = userID;
    
 	DELETE FROM user_inventory 
WHERE
    ID_USER = userID;
    
 	DELETE FROM user_messages 
WHERE
    ID_USER = userID;
    
	DELETE FROM user_pets 
WHERE
    ID_USER = userID;
    
	DELETE FROM user_polls 
WHERE
    ID_USER = userID;
    
	DELETE FROM user_punishment 
WHERE
    ID_USER = userID;
    
    
	DELETE FROM user_quest_info 
WHERE
    ID_USER = userID;
    
 	DELETE FROM user_quest_inventory 
WHERE
    ID_USER = userID;
    
 	DELETE FROM user_quest_record 
WHERE
    ID_USER = userID;
    
	DELETE FROM user_reputation 
WHERE
    ID_USER = userID;
    
	DELETE FROM user_skills 
WHERE
    ID_USER = userID;
    
	DELETE FROM user_spells 
WHERE
    ID_USER = userID;
    
	DELETE FROM user_stats 
WHERE
    ID_USER = userID;      
    
END$$

DELIMITER ;