from DrissionPage import ChromiumPage
import pandas,time

from tool.add_image import add_images_to_excel
from tool.captcha_solver import crack_captcha

page = ChromiumPage()



#打开网页
for i in range(1,8):    #可以爬更多页
    page.get(f'https://bj.ke.com/ershoufang/pg{i}/')




    #把这个网页放入我们的人机验证板块：文字顺序，按照图片点击顺序，单一滑块不能用
    #一定要用自己的用户名和密码
    crack_captcha(page)

    #打开网址先睡一会
    page.wait(2)

    #页面滚动
    for i in range(30):
        # 这里可以设置横向和纵向滚动，1是纵向滚动
        height = page.rect.scroll_position[1]
        page.scroll.down(500)
        # 向下每次滚动500个像素
        # 给点时间让页面加载图片
        time.sleep(0.3)
        # 如果滚动前后的位置相同。说明页面达到的底部
        if height == page.rect.scroll_position[1]:
            break


    #找用户需要的所有数据----先找每一个房子的模块信息的总爹----再找每一个房子的模块信息（儿子）------这个爹包含多个数据是一个列表---用eles
    lis = page.eles('xpath://ul[@class="sellListContent"]/li[@class="clear"]')
    # print(lis)


    #定义一个存储列表
    all_data = []
    #循环取出每个房子信息模块
    for li in lis:
        #再找每个房子的哪些信息
        #"标题":page.ele('xpath:.//div[@class="title"]/a').text

        '''
    // = 找整个页面的元素（全局）。
    .// = 找当前元素内部的元素（局部，避免跨元素干扰）。
        '''
        info = {
            "标题": li.ele('xpath:.//div[@class="title"]/a').text,
            "地址": li.ele('xpath:.//div[@class="positionInfo"]/a').text,
            "描述": li.ele('xpath:.//div[@class="houseInfo"]').text,   #不是再span里面---不用/span
            "总价": li.ele('xpath:.//div[@class="totalPrice totalPrice2"]/span').text,
            "单价": li.ele('xpath:.//div[@class="unitPrice"]/span').text,
            "关注度": li.ele('xpath:.//div[@class="followInfo"]').text,
            "详情网址": li.ele('xpath:./a').attr('href'),   #指点开这个标题而出来的另一个页面---详细描述房子的
            # 找属性，用.attr来获取
            "图片网址": li.ele('xpath:.//img[@class="lj-lazy"]').attr('src')

        }
        # print(info)
        all_data.append(info)
    # print(all_data)

# 不要忘了爬完数据，关闭浏览器---因为不关闭浏览器，程序会一直运行浪费内容
page.quit()


'''
总结
找列表（大框框）时：用 page，因为你要从整个网页把所有房子都圈出来。
找细节（小内容）时：用 li（当前对象），因为你要确保提取的是当前这一套房子的信息，而不是别人的
'''
#还要保存下来，给用户去看一眼，是不是这样的格式  xlsx   .csv
df = pandas.DataFrame(all_data)
df.to_excel('终版交付.xlsx',index=False)

#老板看看这种样式是否符合你的基本需求呢？图片后续我会更改保存在excel里

#传入excel表格，并取出图片链接这一列内容
add_images_to_excel('终版交付.xlsx',pandas.DataFrame(all_data)['图片网址'],'H')