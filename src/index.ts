import { Server } from "@modelcontextprotocol/sdk/server/index.js";
import { StdioServerTransport } from "@modelcontextprotocol/sdk/server/stdio.js";
import {
  CallToolRequestSchema,
  ListToolsRequestSchema,
} from "@modelcontextprotocol/sdk/types.js";
import mysql from "mysql2/promise";
import { google } from "googleapis";
import * as XLSX from "xlsx";
import dotenv from "dotenv";
import path from "path";
import { fileURLToPath } from "url";

// Load .env
const __dirname = path.dirname(fileURLToPath(import.meta.url));
dotenv.config({ path: path.join(__dirname, ".env") });

const pool = mysql.createPool({
  host: process.env.DB_HOST,
  user: process.env.DB_USER,
  password: process.env.DB_PASSWORD,
  database: process.env.DB_NAME,
  port: parseInt(process.env.DB_PORT || "3306"),
});

const TABLE_PREFIX = process.env.TABLE_PREFIX || "g5_";

/**
 * GNUBoard MCP Server
 */
const server = new Server(
  {
    name: "gnuboard-mcp",
    version: "1.0.0",
  },
  {
    capabilities: {
      tools: {},
    },
  }
);

/**
 * Tool: List GNUBoard Boards
 */
server.setRequestHandler(ListToolsRequestSchema, async () => {
  return {
    tools: [
      {
        name: "list_boards",
        description: "List all boards (bo_table) existing in GNUBoard",
        inputSchema: { type: "object", properties: {} },
      },
      {
        name: "get_board_schema",
        description: "Fetch mandatory and optional field columns for a specific board",
        inputSchema: {
          type: "object",
          properties: {
            bo_table: { type: "string", description: "Board table ID (e.g. 'free')" }
          },
          required: ["bo_table"],
        },
      },
      {
        name: "insert_post",
        description: "Insert a new post into a GNUBoard BBS board. Perfect for automated YouTube post entries.",
        inputSchema: {
          type: "object",
          properties: {
            bo_table: { type: "string" },
            wr_subject: { type: "string" },
            wr_content: { type: "string" },
            wr_name: { type: "string", default: "Admin" },
            wr_link1: { type: "string", description: "Link (often used for YouTube URLs)" },
            wr_1: { type: "string", description: "Extra field (can be used for Video ID)" },
          },
          required: ["bo_table", "wr_subject", "wr_content"],
        },
      },
      {
        name: "sync_youtube_playlist",
        description: "Fetch all videos from a YouTube playlist and insert them into a board",
        inputSchema: {
          type: "object",
          properties: {
            playlistId: { type: "string" },
            bo_table: { type: "string" },
          },
          required: ["playlistId", "bo_table"],
        },
      },
      {
        name: "create_board",
        description: "Create a new GNUBoard BBS board (table and config)",
        inputSchema: {
          type: "object",
          properties: {
            bo_table: { type: "string", description: "Board table ID (e.g. 'yt_bible_read_001')" },
            bo_subject: { type: "string", description: "Board display name (e.g. '성경읽기')" }
          },
          required: ["bo_table", "bo_subject"],
        },
      },
      {
        name: "repair_board_count",
        description: "Recalculate and update the bo_count_write in g5_board for a specific board",
        inputSchema: {
          type: "object",
          properties: {
            bo_table: { type: "string" }
          },
          required: ["bo_table"],
        },
      },
      {
        name: "delete_board",
        description: "Completely delete a board table and its configuration from GNUBoard",
        inputSchema: {
          type: "object",
          properties: {
            bo_table: { type: "string" },
            confirm: { type: "boolean", description: "Must be true to delete" }
          },
          required: ["bo_table", "confirm"],
        },
      },
      {
        name: "export_to_excel",
        description: "Export data from a GNUBoard BBS board to an Excel file",
        inputSchema: {
          type: "object",
          properties: {
            bo_table: { type: "string" },
            fileName: { type: "string", description: "Optional file name (e.g. 'board_data.xlsx')" }
          },
          required: ["bo_table"],
        },
      },
    ],
  };
});

/**
 * Handler for tool calls
 */
server.setRequestHandler(CallToolRequestSchema, async (request) => {
  const { name, arguments: args } = request.params;

  try {
    switch (name) {
      case "list_boards": {
        const [rows] = await pool.query(`SELECT bo_table, bo_subject FROM ${TABLE_PREFIX}board`);
        return { content: [{ type: "text", text: JSON.stringify(rows, null, 2) }] };
      }

      case "get_board_schema": {
        const bo_table = args?.bo_table as string;
        const [columns] = await pool.query(`SHOW COLUMNS FROM ${TABLE_PREFIX}write_${bo_table}`);
        return { content: [{ type: "text", text: JSON.stringify(columns, null, 2) }] };
      }

      case "insert_post": {
        const { bo_table, wr_subject, wr_content, wr_name = "admin", wr_link1 = "", wr_1 = "" } = args as any;
        const tableName = `${TABLE_PREFIX}write_${bo_table}`;
        
        // 1. Calculate wr_num (min(wr_num) - 1)
        const [[{ minNum }]] = await pool.query(`SELECT IFNULL(MIN(wr_num), 0) as minNum FROM ${tableName}`) as any;
        const targetNum = minNum - 1;

        const now = new Date().toISOString().slice(0, 19).replace('T', ' ');
        const query = `
          INSERT INTO ${tableName} 
          (wr_num, wr_reply, wr_parent, wr_comment, wr_option, wr_subject, wr_content, wr_link1, wr_link2, wr_name, wr_datetime, wr_1) 
          VALUES 
          (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        `;
        
        const [res] = await pool.query(query, [
            targetNum, '', 0, 0, 'html1', 
            wr_subject, wr_content, wr_link1, '', 
            wr_name, now, wr_1
        ]);
        
        const insertId = (res as any).insertId;
        
        // 2. Set wr_parent = wr_id
        await pool.query(`UPDATE ${tableName} SET wr_parent = ? WHERE wr_id = ?`, [insertId, insertId]);

        // 3. Update g5_board count
        await pool.query(`
          UPDATE ${TABLE_PREFIX}board 
          SET bo_count_write = (SELECT COUNT(*) FROM ${tableName} WHERE wr_is_comment = 0)
          WHERE bo_table = ?
        `, [bo_table]);

        return { 
          content: [{ 
            type: "text", 
            text: `Successfully registered at [${bo_table}]. ID: ${insertId}, Num: ${targetNum}` 
          }] 
        };
      }

      case "sync_youtube_playlist": {
        const { playlistId, bo_table } = args as any;
        const youtube = google.youtube({
          version: "v3",
          auth: process.env.YOUTUBE_API_KEY,
        });

        let videoList: any[] = [];
        let nextPageToken: string | undefined = undefined;

        // 1. Fetch all items from the playlist (350+ items)
        do {
          const response = await youtube.playlistItems.list({
            playlistId,
            part: ["snippet"],
            maxResults: 50,
            pageToken: nextPageToken,
          });

          videoList = videoList.concat(response.data.items || []);
          nextPageToken = response.data.nextPageToken as string | undefined;
        } while (nextPageToken);

        // 2. Insert into GNUBoard
        const tableName = `${TABLE_PREFIX}write_${bo_table}`;
        let successCount = 0;
        let skippedCount = 0;

        // [New: Duplicate Check] Get existing video IDs from wr_2
        const [existingVideos] = await pool.query(`SELECT wr_2 FROM ${tableName} WHERE wr_is_comment = 0`) as any;
        const existingVideoIds = new Set(existingVideos.map((v: any) => v.wr_2));

        // Get initial minNum
        const [[{ startingMinNum }]] = await pool.query(`SELECT IFNULL(MIN(wr_num), 0) as startingMinNum FROM ${tableName}`) as any;
        let currentMinNum = startingMinNum;

        for (const video of videoList) {
          const title = video.snippet.title;
          const description = video.snippet.description;
          const videoId = video.snippet.resourceId.videoId;

          // Skip if already exists
          if (existingVideoIds.has(videoId)) {
            skippedCount++;
            continue;
          }

          const videoUrl = `https://www.youtube.com/watch?v=${videoId}`;
          const now = new Date().toISOString().slice(0, 19).replace('T', ' ');

          try {
            currentMinNum -= 1;
            const query = `
              INSERT INTO ${tableName} 
              (wr_num, wr_reply, wr_parent, wr_comment, wr_option, wr_subject, wr_content, wr_link1, wr_link2, wr_name, wr_datetime, wr_1, wr_2) 
              VALUES 
              (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            `;
            
            const [res] = await pool.query(query, [
                currentMinNum, '', 0, 0, 'html1', 
                title, description, videoUrl, '', 
                'Admin', now, playlistId, videoId
            ]);
            
            const insertId = (res as any).insertId;
            await pool.query(`UPDATE ${tableName} SET wr_parent = ? WHERE wr_id = ?`, [insertId, insertId]);
            successCount++;
          } catch (err) {
            console.error(`Failed to insert ${title}:`, err);
          }
        }

        // 3. Update Sync Final Counts
        await pool.query(`
          UPDATE ${TABLE_PREFIX}board 
          SET bo_count_write = (SELECT COUNT(*) FROM ${tableName} WHERE wr_is_comment = 0)
          WHERE bo_table = ?
        `, [bo_table]);

        return {
          content: [{
            type: "text",
            text: `Sync complete. Fetched ${videoList.length} videos. Success: ${successCount}, Skipped (Duplicate): ${skippedCount}.`
          }]
        };
      }

      case "repair_board_count": {
        const { bo_table } = args as any;
        const tableName = `${TABLE_PREFIX}write_${bo_table}`;
        await pool.query(`
          UPDATE ${TABLE_PREFIX}board 
          SET bo_count_write = (SELECT COUNT(*) FROM ${tableName} WHERE wr_is_comment = 0)
          WHERE bo_table = ?
        `, [bo_table]);
        return { content: [{ type: "text", text: `Counter for [${bo_table}] repaired.` }] };
      }

      case "delete_board": {
        const { bo_table, confirm } = args as any;
        if (!confirm) throw new Error("Deletion not confirmed.");
        
        await pool.query(`DROP TABLE IF EXISTS ${TABLE_PREFIX}write_${bo_table}`);
        await pool.query(`DELETE FROM ${TABLE_PREFIX}board WHERE bo_table = ?`, [bo_table]);
        
        return { content: [{ type: "text", text: `Board [${bo_table}] and its data table have been permanently deleted.` }] };
      }

      case "export_to_excel": {
        const { bo_table, fileName = `${bo_table}_export.xlsx` } = args as any;
        const tableName = `${TABLE_PREFIX}write_${bo_table}`;
        
        // 1. Fetch data
        const [rows] = await pool.query(`SELECT wr_id as ID, wr_subject as Title, wr_name as Author, wr_datetime as Date, wr_link1 as Link, wr_1 as PlaylistID, wr_2 as VideoID FROM ${tableName} WHERE wr_is_comment = 0 ORDER BY wr_id ASC`) as any;

        if (rows.length === 0) {
          return { content: [{ type: "text", text: "No data to export." }] };
        }

        // 2. Create XLSX Workbook
        const worksheet = XLSX.utils.json_to_sheet(rows);
        const workbook = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(workbook, worksheet, "Sheet1");

        // 3. Write file
        const filePath = path.join(process.cwd(), fileName);
        XLSX.writeFile(workbook, filePath);

        return { content: [{ type: "text", text: `Successfully exported ${rows.length} rows to [${fileName}]` }] };
      }

      case "create_board": {
        const { bo_table, bo_subject } = args as any;
        
        // 1. Create table (Standard G5 write table structure)
        const createTableQuery = `
          CREATE TABLE IF NOT EXISTS ${TABLE_PREFIX}write_${bo_table} (
            wr_id int(11) NOT NULL AUTO_INCREMENT,
            wr_num int(11) NOT NULL DEFAULT '0',
            wr_reply varchar(10) NOT NULL DEFAULT '',
            wr_parent int(11) NOT NULL DEFAULT '0',
            wr_is_comment tinyint(4) NOT NULL DEFAULT '0',
            wr_comment int(11) NOT NULL DEFAULT '0',
            wr_comment_reply varchar(5) NOT NULL DEFAULT '',
            ca_name varchar(255) NOT NULL DEFAULT '',
            wr_option set('html1','html2','secret','mail') NOT NULL DEFAULT '',
            wr_subject varchar(255) NOT NULL DEFAULT '',
            wr_content text NOT NULL,
            wr_link1 text NOT NULL,
            wr_link2 text NOT NULL,
            wr_link1_hit int(11) NOT NULL DEFAULT '0',
            wr_link2_hit int(11) NOT NULL DEFAULT '0',
            wr_hit int(11) NOT NULL DEFAULT '0',
            wr_good int(11) NOT NULL DEFAULT '0',
            wr_nogood int(11) NOT NULL DEFAULT '0',
            wr_name varchar(255) NOT NULL DEFAULT '',
            wr_password varchar(255) NOT NULL DEFAULT '',
            wr_email varchar(255) NOT NULL DEFAULT '',
            wr_homepage varchar(255) NOT NULL DEFAULT '',
            wr_datetime datetime NOT NULL DEFAULT '0000-00-00 00:00:00',
            wr_file int(11) NOT NULL DEFAULT '0',
            wr_last datetime NOT NULL DEFAULT '0000-00-00 00:00:00',
            wr_ip varchar(255) NOT NULL DEFAULT '',
            wr_facebook_user varchar(255) NOT NULL DEFAULT '',
            wr_twitter_user varchar(255) NOT NULL DEFAULT '',
            wr_1 varchar(255) NOT NULL DEFAULT '',
            wr_2 varchar(255) NOT NULL DEFAULT '',
            wr_3 varchar(255) NOT NULL DEFAULT '',
            wr_4 varchar(255) NOT NULL DEFAULT '',
            wr_5 varchar(255) NOT NULL DEFAULT '',
            wr_6 varchar(255) NOT NULL DEFAULT '',
            wr_7 varchar(255) NOT NULL DEFAULT '',
            wr_8 varchar(255) NOT NULL DEFAULT '',
            wr_9 varchar(255) NOT Korea NOT NULL DEFAULT '',
            wr_10 varchar(255) NOT NULL DEFAULT '',
            PRIMARY KEY (wr_id),
            KEY wr_num_reply_parent (wr_num,wr_reply,wr_parent),
            KEY wr_is_comment (wr_is_comment),
            KEY wr_parent (wr_parent)
          ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;
        `;
        
        // 2. Insert config into g5_board
        const insertBoardQuery = `
          INSERT INTO ${TABLE_PREFIX}board 
          (bo_table, bo_subject, bo_device, bo_admin, bo_list_level, bo_read_level, 
           bo_write_level, bo_reply_level, bo_comment_level, bo_count_modify, bo_count_delete, 
           bo_read_point, bo_write_point, bo_comment_point, bo_download_point, 
           bo_use_category, bo_category_list, bo_use_sideview, bo_use_file_content, 
           bo_use_secret, bo_use_dhtml_editor, bo_use_rss_view, bo_use_good, bo_use_nogood, 
           bo_use_name, bo_use_signature, bo_use_ip_view, bo_use_list_view, bo_use_list_file, 
           bo_use_list_content, bo_table_width, bo_subject_len, bo_mobile_subject_len, 
           bo_page_rows, bo_mobile_page_rows, bo_new, bo_hot, bo_image_width, 
           bo_order, bo_use_search, bo_skin, bo_mobile_skin, bo_include_head, bo_include_tail, 
           bo_content_head, bo_content_tail, bo_mobile_content_head, bo_mobile_content_tail, 
           bo_insert_content, bo_gallery_cols, bo_gallery_width, bo_gallery_height, 
           bo_mobile_gallery_width, bo_mobile_gallery_height, bo_upload_size, 
           bo_reply_order, bo_use_email, bo_sort_field, bo_1_subj, bo_2_subj, bo_3_subj, 
           bo_4_subj, bo_5_subj, bo_6_subj, bo_7_subj, bo_8_subj, bo_9_subj, bo_10_subj, 
           bo_1, bo_2, bo_3, bo_4, bo_5, bo_6, bo_7, bo_8, bo_9, bo_10)
          VALUES 
          (?, ?, 'both', '', 1, 1, 1, 1, 1, 0, 0, 0, 0, 0, 0, 
           0, '', 0, 0, 0, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 97, 60, 30, 
           15, 15, 24, 100, 600, 0, 1, 'basic', 'basic', '', '', '', '', '', '', '', 
           4, 174, 124, 125, 100, 1048576, 1, 0, '', '', '', 
           '', '', '', '', '', '', '', '', '', '', '', '', '', '', '', '', '', '')
        `;

        try {
          await pool.query(createTableQuery);
          await pool.query(insertBoardQuery, [bo_table, bo_subject]);
          return { content: [{ type: "text", text: `Successfully created board [${bo_table}: ${bo_subject}]` }] };
        } catch (error: any) {
          return { content: [{ type: "text", text: `Failed: ${error.message}` }], isError: true };
        }
      }

      default:
        throw new Error(`Unknown tool: ${name}`);
    }
  } catch (error: any) {
    return {
      content: [{ type: "text", text: `Error: ${error.message}` }],
      isError: true,
    };
  }
});

/**
 * Start Server
 */
async function main() {
  const transport = new StdioServerTransport();
  await server.connect(transport);
  console.error("GNUBoard MCP Server running on stdio");
}

main().catch((error) => {
  console.error("Server error:", error);
  process.exit(1);
});
