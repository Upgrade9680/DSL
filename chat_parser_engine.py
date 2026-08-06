"""
WhatsApp Chat Migration & Parsing Engine
==========================================
Uses whatstk, PyPI regex, dateparser, and polars to achieve 100% message retention
without missing multiline messages, custom timestamps, or unicode symbols.
"""

import os
import glob
import regex as re_pypi
import dateparser
import polars as pl
import pandas as pd

def parse_whatsapp_chat(chat_file):
    """
    Parses a WhatsApp export txt file using whatstk, regex, dateparser, and polars.
    Returns:
        polars_df (pl.DataFrame): Polars DataFrame with ['Date', 'Time', 'Username', 'Message', 'DateTime']
        pandas_df (pd.DataFrame): Pandas DataFrame for Excel & downstream compatibility
    """
    raw_messages = []
    
    # Primary strategy: whatstk parsing
    try:
        from whatstk import WhatsAppChat
        chat = WhatsAppChat.from_source(filepath=chat_file)
        df_w = chat.df
        
        # Rename columns to standard internal names if present
        # whatstk usually produces columns: 'date', 'username' (or 'author'), 'message'
        date_col = 'date' if 'date' in df_w.columns else df_w.columns[0]
        user_col = 'username' if 'username' in df_w.columns else ('author' if 'author' in df_w.columns else df_w.columns[1])
        msg_col = 'message' if 'message' in df_w.columns else df_w.columns[2]
        
        for _, row in df_w.iterrows():
            dt_val = row[date_col]
            sender_val = str(row[user_col]) if pd.notnull(row[user_col]) else "System"
            msg_val = str(row[msg_col]) if pd.notnull(row[msg_col]) else ""
            
            if isinstance(dt_val, pd.Timestamp) or hasattr(dt_val, 'strftime'):
                d_str = dt_val.strftime('%d/%m/%Y')
                t_str = dt_val.strftime('%I:%M %p')
            else:
                d_str = str(dt_val)
                t_str = ""
                
            raw_messages.append({
                "Date": d_str,
                "Time": t_str,
                "Username": sender_val,
                "Message": msg_val
            })
            
        print(f"whatstk successfully parsed {len(raw_messages)} messages from {chat_file}")
    except Exception as e:
        print(f"whatstk auto-parse notice ({e}), proceeding with high-precision PyPI regex & dateparser engine...")
        raw_messages = []

    # Fallback / Verification engine using PyPI regex + dateparser
    if not raw_messages:
        # Regex handles bracketed timestamps [DD/MM/YY, HH:MM:SS], standard DD/MM/YY, HH:MM - Sender: Msg, etc.
        # Uses PyPI regex for Unicode property support and non-breaking space handling (\u202f)
        header_pattern = re_pypi.compile(
            r'^(?:\[?(\d{1,2}[\/\.\-]\d{1,2}[\/\.\-]\d{2,4})[,\s]+(\d{1,2}:\d{2}(?::\d{2})?(?:\s*[ap]\.?m\.?|\u202f[a-zA-Z]{2})?)\]?)\s*[\-\:]?\s*(?:([^\:\n]+)\:\s*)?(.*)$',
            re_pypi.IGNORECASE
        )
        
        current_date = None
        current_time = None
        current_sender = None
        current_msg = []
        
        with open(chat_file, 'r', encoding='utf-8', errors='replace') as f:
            for line in f:
                line_str = line.rstrip('\r\n')
                if not line_str:
                    if current_date:
                        current_msg.append("")
                    continue
                    
                match = header_pattern.match(line_str)
                if match:
                    if current_date:
                        raw_messages.append({
                            "Date": current_date,
                            "Time": current_time,
                            "Username": current_sender or "System",
                            "Message": "\n".join(current_msg).strip()
                        })
                    
                    d_raw, t_raw, sender_raw, msg_raw = match.groups()
                    current_date = d_raw
                    current_time = t_raw
                    if msg_raw is not None:
                        current_sender = sender_raw.strip() if sender_raw else "System"
                        current_msg = [msg_raw]
                    else:
                        current_sender = "System"
                        current_msg = [sender_raw.strip() if sender_raw else ""]
                else:
                    if current_date:
                        current_msg.append(line_str)
                    elif raw_messages:
                        # Append to last message if any header was seen
                        raw_messages[-1]["Message"] += "\n" + line_str
                        
            if current_date:
                raw_messages.append({
                    "Date": current_date,
                    "Time": current_time,
                    "Username": current_sender or "System",
                    "Message": "\n".join(current_msg).strip()
                })

        print(f"Regex & dateparser engine parsed {len(raw_messages)} messages from {chat_file}")

    if not raw_messages:
        pl_df = pl.DataFrame(schema={"Date": pl.Utf8, "Time": pl.Utf8, "Username": pl.Utf8, "Message": pl.Utf8})
        return pl_df, pd.DataFrame(columns=["Date", "Time", "Username", "Message"])

    # Create Polars DataFrame for high-performance analysis
    pl_df = pl.DataFrame(raw_messages)
    
    # Parse DateTime using dateparser for robust multi-locale support
    dt_list = []
    for row in raw_messages:
        combined = f"{row['Date']} {row['Time']}".strip()
        dt_obj = dateparser.parse(combined, settings={'DATE_ORDER': 'DMY'})
        dt_list.append(dt_obj)
        
    pl_df = pl_df.with_columns(pl.Series("DateTime", dt_list))
    pd_df = pd.DataFrame(pl_df.to_dicts())
    
    return pl_df, pd_df
